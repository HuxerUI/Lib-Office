#include "test_support.h"

#include <string>

using namespace huxerui;
using namespace huxerui::office;

namespace office_test {
namespace {

OfficeController MakeWordController() {
  OfficeDocument doc = OfficeDocument::CreateWord("Feature Spec");
  doc.AppendParagraph("Heading", 1);
  doc.AppendParagraph("First body paragraph with enough words to wrap across lines.", 0);
  doc.AppendParagraph("Second body paragraph.", 0);
  return OfficeController(std::move(doc));
}

const OfficeParagraph& Para(const OfficeController& c, std::size_t i) {
  return c.Document()->Word()->blocks[i].paragraph;
}

void TestParagraphSettingsApplyAndRoundTrip() {
  std::cout << "Running TestParagraphSettingsApplyAndRoundTrip...\n";
  OfficeController c = MakeWordController();
  c.SelectBlock(1);
  ParagraphSettings s;
  s.align = ParagraphAlign::Justify;
  s.outline_level = 2;
  s.indent_left_pt = 18.0;
  s.indent_right_pt = 12.0;
  s.first_line_indent_pt = -24.0;
  s.space_before_pt = 6.0;
  s.space_after_pt = 9.0;
  s.line_spacing = 1.5;
  s.shading_rgb = "E8F0FE";
  s.page_break_before = true;
  s.keep_with_next = true;
  s.keep_lines_together = true;
  s.widow_control = false;
  EXPECT(c.ApplySelectedParagraphSettings(s));
  const auto& p = Para(c, 1);
  EXPECT(p.align == ParagraphAlign::Justify);
  EXPECT(p.heading_level == 2);
  EXPECT(Near(p.indent_left_pt, 18.0));
  EXPECT(Near(p.indent_right_pt, 12.0));
  EXPECT(Near(p.first_line_indent_pt, -24.0));
  EXPECT(Near(p.line_spacing, 1.5));
  EXPECT(p.shading_rgb == "E8F0FE");
  EXPECT(p.keep_lines_together && !p.widow_control && p.page_break_before && p.keep_with_next);
  EXPECT(c.CanUndo());
  EXPECT(c.Undo());
  EXPECT(Para(c, 1).indent_right_pt < 0.01);
  EXPECT(c.Redo());

  auto bytes = c.Document()->SaveToBytes();
  EXPECT(bytes.Succeeded());
  auto reopened = OfficeDocument::Open(bytes.Value());
  EXPECT(reopened.Succeeded());
  const auto& rp = reopened.Value().Word()->blocks[1].paragraph;
  EXPECT(Near(rp.indent_right_pt, 12.0));
  EXPECT(Near(rp.first_line_indent_pt, -24.0));
  EXPECT(rp.keep_lines_together);
  EXPECT(!rp.widow_control);
  EXPECT(rp.page_break_before && rp.keep_with_next);
  EXPECT(rp.align == ParagraphAlign::Justify);
}

void TestParagraphSettingsClampAndBodyLevel() {
  std::cout << "Running TestParagraphSettingsClampAndBodyLevel...\n";
  OfficeController c = MakeWordController();
  c.SelectBlock(0);
  ParagraphSettings s;
  s.outline_level = 0;
  s.indent_left_pt = 9999.0;
  s.first_line_indent_pt = -9999.0;
  s.line_spacing = 99.0;
  s.space_before_pt = -10.0;
  EXPECT(c.ApplySelectedParagraphSettings(s));
  const auto& p = Para(c, 0);
  EXPECT(p.heading_level == 0);
  EXPECT(p.style_id.rfind("Heading", 0) != 0);
  EXPECT(Near(p.indent_left_pt, 240.0));
  EXPECT(Near(p.first_line_indent_pt, -72.0));
  EXPECT(Near(p.line_spacing, 4.0));
  EXPECT(Near(p.space_before_pt, 0.0));
}

} // namespace

void RunWordFeatureTests() {
  TestParagraphSettingsApplyAndRoundTrip();
  TestParagraphSettingsClampAndBodyLevel();
}

} // namespace office_test
