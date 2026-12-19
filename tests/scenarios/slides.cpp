#include "../test_support.h"

#include <algorithm>

using namespace huxerui::office;

namespace {

void CheckSlideIds(const OfficeDocument& doc) {
  const auto* deck = doc.AsPresentation();
  REQUIRE(deck);
  REQUIRE(deck->slides.size() == 2);
  const auto& slides = deck->slides;
  CHECK(slides[0].index == 1);
  CHECK(slides[1].index == 2);
  CHECK(slides[0].slide_id != slides[1].slide_id);
}

TEST_CASE("A duplicated slide has its own identifier before saving", "[scenario][presentation][P01-01]") {
  OfficeController controller(OfficeDocument::CreatePresentation("Main"));
  REQUIRE(controller.Presentation().DuplicateActiveSlide().has_value());
  CheckSlideIds(*controller.Document());

  const auto bytes = controller.Document()->SaveToBytes();
  REQUIRE(bytes.Succeeded());
  const auto reopened = OfficeDocument::Open(bytes.Value());
  REQUIRE(reopened.Succeeded());
  CheckSlideIds(reopened.Value());
}

TEST_CASE("A new slide does not reuse a surviving identifier after deleting a page", "[scenario][presentation][P01-02]") {
  auto document = OfficeDocument::CreatePresentation("First");
  REQUIRE(document.AddSlide("Second").has_value());
  REQUIRE(document.DeleteSlide(0));
  REQUIRE(document.AddSlide("Third").has_value());
  CheckSlideIds(document);
}

TEST_CASE("Deleting a selected page clears its objects and preserves a usable undo target", "[scenario][P01-03]") {
  OfficeController ctrl(OfficeDocument::CreatePresentation());
  auto deck = ctrl.Presentation();
  REQUIRE(deck.AddSlide("Last", "Body"));
  deck.SetSelectedElements({0, 1});
  REQUIRE(deck.DeleteActiveSlide());
  CHECK(deck.ActiveSlideIndex() == 0);
  CHECK_FALSE(deck.SelectedElementIndex());
  CHECK(deck.SelectedElements().empty());
  REQUIRE(ctrl.Undo());
  CHECK(deck.ActiveSlideIndex() == 1);
  REQUIRE(ctrl.Redo());
  CHECK(deck.ActiveSlideIndex() == 0);
}

TEST_CASE("Rejected page commands do not enter the undo stack", "[scenario][P01-04]") {
  OfficeController ctrl(OfficeDocument::CreatePresentation());
  auto deck = ctrl.Presentation();
  CHECK_FALSE(deck.DeleteActiveSlide());
  CHECK_FALSE(deck.MoveSlideTo(0, 0));
  CHECK_FALSE(deck.MoveSlideTo(0, 9));
  CHECK_FALSE(deck.MoveActiveSlide(-1));
  CHECK_FALSE(ctrl.CanUndo());
  CHECK_FALSE(ctrl.IsDirty());
  CHECK(deck.ActiveSlideIndex() == 0);
}

TEST_CASE("Slide order changes keep notes and animation with their original page", "[scenario][P01-05][P01-06][P01-07]") {
  OfficeController ctrl(OfficeDocument::CreatePresentation());
  auto deck = ctrl.Presentation();
  REQUIRE(deck.AddSlide("Topic", "One"));
  REQUIRE(deck.EditActiveSlideNotes("Private"));
  deck.SelectElement(0);
  REQUIRE(deck.SetSelectedElementAnimation(EntranceAnimation::Fade));
  REQUIRE(deck.DuplicateActiveSlide());
  REQUIRE(deck.EditActiveSlideTitle("Copy"));
  REQUIRE(deck.EditActiveSlideNotes("Rehearse"));
  const auto id = ctrl.Document()->AsPresentation()->slides.back().slide_id;
  REQUIRE(deck.MoveSlideTo(2, 0));
  for (bool overview : {true, false}) {
    deck.SetSlideSorterMode(overview);
    CHECK(deck.SlideSorterMode() == overview);
    CHECK(deck.ActiveSlideIndex() == 0);
    CHECK(ctrl.Document()->AsPresentation()->slides.at(deck.ActiveSlideIndex()).slide_id == id);
  }
  deck.SetPresenting(true);
  CHECK(deck.ActiveSlideIndex() == 0);
  CHECK(ctrl.Document()->AsPresentation()->slides.at(deck.ActiveSlideIndex()).NotesText() == "Rehearse");
  deck.SetPresenting(false);
  deck.SetActiveSlide(2);
  REQUIRE(deck.DeleteActiveSlide());
  auto bytes = ctrl.Document()->SaveToBytes();
  REQUIRE(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  REQUIRE(reopened.Succeeded());
  const auto& slides = reopened->AsPresentation()->slides;
  REQUIRE(slides.size() == 2);
  CHECK(slides.front().slide_id == id);
  CHECK(slides.front().title == "Copy");
  CHECK(slides.front().NotesText() == "Rehearse");
  REQUIRE_FALSE(slides.front().elements.empty());
  CHECK(slides.front().elements.front().entrance_animation == EntranceAnimation::Fade);
  CHECK(slides.back().NotesText().empty());
}

TEST_CASE("Multiline body and title edits preserve blank paragraphs", "[scenario][P01-08]") {
  auto doc = OfficeDocument::CreatePresentation();
  REQUIRE(doc.AddSlide("Before", "Original"));
  REQUIRE(doc.SetSlideTitle(1, "After"));
  OfficeController ctrl(std::move(doc));
  auto deck = ctrl.Presentation();
  deck.SetActiveSlide(1);
  REQUIRE(deck.EditActiveSlideBody("First\r\n\r\nLast\n"));
  const auto& slide = ctrl.Document()->AsPresentation()->slides[1];
  CHECK(slide.title == "After");
  CHECK(slide.elements.front().paragraphs.front().runs.front().text == "After");
  const auto& paras = slide.elements[1].paragraphs;
  REQUIRE(paras.size() == 4);
  CHECK(paras.front().runs.front().text == "First");
  CHECK(paras[2].runs.front().text == "Last");
  CHECK_FALSE(ctrl.Document()->Search("Last").empty());
}

TEST_CASE("Duplicate and invalid element selections never move an object twice", "[scenario][P03-02]") {
  OfficeController ctrl(OfficeDocument::CreatePresentation());
  auto deck = ctrl.Presentation();
  REQUIRE(deck.AddSlide("Title", "Text"));
  deck.SetSelectedElements({1, 1, 999});
  REQUIRE(deck.SelectedElements() == std::vector<std::size_t>{1});
  auto x = [&] { return ctrl.Document()->AsPresentation()->slides[1].elements[1].x_pt; };
  const auto before = x();
  REQUIRE(deck.MoveElementsBy({1, 1, 999}, 12, 0));
  CHECK(x() == before + 12);
  REQUIRE(ctrl.Undo());
  CHECK(x() == before);
}

TEST_CASE("Navigation stops a preview and skips hidden slides only during a show", "[scenario][P05-01][P05-03]") {
  OfficeController ctrl(OfficeDocument::CreatePresentation());
  auto deck = ctrl.Presentation();
  REQUIRE(deck.AddSlide("Hidden"));
  REQUIRE(deck.ToggleActiveSlideHidden());
  REQUIRE(deck.AddSlide("Last"));
  deck.SelectElement(0);
  REQUIRE(deck.SetSelectedElementAnimation(EntranceAnimation::Fade));
  REQUIRE(deck.StartAnimationPreview());
  REQUIRE(deck.StepAnimationPreview(1));
  REQUIRE(deck.SeekAnimationPreview(-1));
  CHECK(deck.AnimationPreviewElapsedMs() == 0);
  REQUIRE(deck.SeekAnimationPreview(1e9));
  CHECK(deck.AnimationPreviewElapsedMs() == deck.AnimationTimelineTotalMs());
  deck.StopAnimationPreview();
  CHECK_FALSE(deck.IsAnimationPreviewPlaying());
  CHECK(deck.AnimationPreviewElapsedMs() == 0);
  CHECK_FALSE(deck.StepAnimationPreview(100));
  REQUIRE(deck.StartAnimationPreview());
  deck.PrevSlide();
  CHECK_FALSE(deck.IsAnimationPreviewPlaying());
  CHECK(deck.ActiveSlideIndex() == 1);
  deck.SetActiveSlide(0);
  deck.SetPresenting(true);
  deck.NextSlide();
  CHECK(deck.ActiveSlideIndex() == 2);
  deck.PrevSlide();
  CHECK(deck.ActiveSlideIndex() == 0);
  deck.SetPresenting(false);
  deck.NextSlide();
  CHECK(deck.ActiveSlideIndex() == 1);
}

TEST_CASE("Master reset keeps custom elements and invalid commands leave history intact", "[scenario][P04-02][P04-07]") {
  OfficeController ctrl(OfficeDocument::CreatePresentation());
  auto deck = ctrl.Presentation();
  REQUIRE(deck.AddSlide("Quarterly", "Sales"));
  REQUIRE(deck.AddTextBox("Do not reset"));
  REQUIRE(deck.SetActiveSlideBackground("CCDDFF"));
  REQUIRE(deck.ResetSlidePlaceholdersToMaster());
  auto depth = ctrl.UndoCount();
  CHECK_FALSE(deck.ApplyMasterLayoutToActiveSlide(200));
  CHECK_FALSE(deck.DeleteMasterElement(200));
  CHECK(ctrl.UndoCount() == depth);
  const auto bytes = ctrl.Document()->SaveToBytes();
  REQUIRE(bytes.Succeeded());
  const auto saved = OfficeDocument::Open(bytes.Value());
  REQUIRE(saved.Succeeded());
  REQUIRE(saved->AsPresentation()->slides.size() == 2);
  CHECK(saved->AsPresentation()->slides[1].title == "Quarterly");
  CHECK_FALSE(saved->Search("Do not reset").empty());
  CHECK_FALSE(saved->Search("Sales").empty());
}

TEST_CASE("Writer repairs invalid and duplicate IDs without taking a later page's valid ID", "[scenario][P01-02]") {
  auto doc = OfficeDocument::CreatePresentation();
  REQUIRE(doc.AddSlide("Two"));
  REQUIRE(doc.AddSlide("Three"));
  auto& slides = doc.AsPresentation()->slides;
  slides[0].slide_id = "invalid";
  slides[1].slide_id = "256";
  slides[2].slide_id = "256";
  auto bytes = doc.SaveToBytes();
  REQUIRE(bytes.Succeeded());
  const auto saved = OfficeDocument::Open(bytes.Value());
  REQUIRE(saved.Succeeded());
  auto& reopened = saved->AsPresentation()->slides;
  REQUIRE(reopened.size() == 3);
  CHECK(reopened[1].slide_id == "256");
  CHECK(reopened[0].slide_id != reopened[1].slide_id);
  CHECK(reopened[2].slide_id != reopened[1].slide_id);
  CHECK(reopened[2].slide_id != reopened[0].slide_id);
}

TEST_CASE("Connector endpoints remain bound to their shapes after deletion, stacking and reopen", "[scenario][presentation][P03-01]") {
  OfficeController ctrl(OfficeDocument::CreatePresentation());
  auto deck = ctrl.Presentation();
  const auto first = ctrl.Document()->AsPresentation()->slides.front().elements.size();
  REQUIRE(deck.AddShape(SlideShapeKind::Rectangle, "Delete"));
  REQUIRE(deck.AddShape(SlideShapeKind::Ellipse, "Left"));
  REQUIRE(deck.AddShape(SlideShapeKind::Rectangle, "Right"));
  REQUIRE(deck.ConnectElements(first + 1, first + 2));
  REQUIRE(deck.RemoveElement(first));
  REQUIRE(deck.ReorderElementZ(first, true));
  const auto bytes = ctrl.SaveToBytes();
  REQUIRE(bytes.Succeeded());
  const auto copy = OfficeDocument::Open(bytes.Value());
  REQUIRE(copy.Succeeded());
  const auto& shapes = copy->AsPresentation()->slides.at(0).elements;
  const auto link = std::ranges::find(shapes, SlideShapeKind::Connector, &SlideElement::shape_kind);
  REQUIRE(link != shapes.end());
  REQUIRE(link->connect_start_element);
  REQUIRE(link->connect_end_element);
  CHECK(shapes.at(*link->connect_start_element).PlainText() == "Left");
  CHECK(shapes.at(*link->connect_end_element).PlainText() == "Right");
}

TEST_CASE("Hidden slides and speaker notes are opt-in across export and chunk readers", "[scenario][presentation][O01-01][O02-05][C05-06]") {
  auto doc = OfficeDocument::CreatePresentation("Intro");
  REQUIRE(doc.AddSlide("Private", "Token body"));
  REQUIRE(doc.SetSlideNotes(1, "Token notes"));
  auto& last = doc.AsPresentation()->slides.back();
  last.hidden = true;
  last.comments.push_back({.author = "Reviewer", .text = "Token comment", .replies = {"Token reply"}});
  CHECK(doc.Search("Token", {.search_notes = false, .search_comments = false}).size() == 1);
  const auto review = doc.Search("Token", {.search_notes = true, .search_comments = true});
  REQUIRE(review.size() >= 3);
  CHECK(review.back().kind == SearchMatchKind::CommentReply);
  CHECK(review.back().slide_index == 1);
  const auto data = doc.SaveToBytes();
  REQUIRE(data.Succeeded());
  auto pkg = OfficePackage::Open(data.Value());
  REQUIRE(pkg.Succeeded());
  auto imported = pkg->ReadDocument();
  REQUIRE(imported.Succeeded());
  for (bool hidden : {false, true}) {
    for (bool notes : {false, true}) {
      CAPTURE(hidden, notes);
      const auto md = OfficeExporter::ToMarkdown(imported.Value(), {.include_speaker_notes = notes, .include_hidden_slides = hidden});
      CHECK((md.find("Token body") != md.npos) == hidden);
      CHECK((md.find("Token notes") != md.npos) == (hidden && notes));
      DocumentChunker chunker({.include_speaker_notes = notes, .include_comments = true, .include_hidden_content = hidden});
      const auto chunks = chunker.Chunk(imported.Value());
      std::string streamed;
      std::size_t count = 0;
      const auto result = chunker.StreamChunks(pkg.Value(), [&](const DocumentChunk& chunk) {
        CHECK(chunk.source_locator == chunks.at(count).source_locator);
        streamed += chunk.markdown;
        ++count;
        return true;
      });
      REQUIRE(result.Succeeded());
      CHECK(count == chunks.size());
      CHECK((streamed.find("Token notes") != streamed.npos) == (notes && hidden));
      CHECK((streamed.find("Token reply") != streamed.npos) == hidden);
    }
  }
}

TEST_CASE("New presentations supply the complete PowerPoint theme style matrix", "[scenario][presentation][P04-05][O04-08]") {
  auto deck = OfficeDocument::CreatePresentation("Presentation");
  REQUIRE(deck.AddSlide("Second", "Confirmed slide"));
  REQUIRE(deck.SetSlideNotes(1, "Notes"));
  for (int pass = 0; pass < 2; ++pass) {
    auto bytes = deck.SaveToBytes();
    REQUIRE(bytes.Succeeded());
    auto pkg = OfficePackage::Open(bytes.Value());
    REQUIRE(pkg.Succeeded());
    const auto theme = pkg->ReadPart("ppt/theme/theme1.xml");
    REQUIRE(theme.Succeeded());
    const std::string_view xml(reinterpret_cast<const char*>(theme->data()), theme->size());
    auto check = [&](std::string list, std::string_view item) {
      CAPTURE(pass, list);
      const auto begin = xml.find("<a:" + list + ">");
      REQUIRE(begin != xml.npos);
      const auto end = xml.find("</a:" + list + ">", begin);
      REQUIRE(end != xml.npos);
      const auto styles = xml.substr(begin, end - begin);
      std::size_t count = 0;
      for (auto pos = styles.find(item); pos != styles.npos; pos = styles.find(item, pos + item.size())) ++count;
      CHECK(count >= 3);
    };
    check("fillStyleLst", "<a:solidFill>");
    check("lnStyleLst", "<a:ln ");
    check("effectStyleLst", "<a:effectStyle>");
    check("bgFillStyleLst", "<a:solidFill>");
    auto reopened = pkg->ReadDocument();
    REQUIRE(reopened.Succeeded());
    deck = std::move(reopened.Value());
  }
}

} // namespace
