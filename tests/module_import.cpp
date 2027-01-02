import std;
import huxerui.office;

using namespace huxerui::office;

namespace {

template <class Check>
bool RoundTrip(const OfficeDocument& doc, Check check) {
  const auto bytes = doc.SaveToBytes();
  if (!bytes.Succeeded()) return false;
  const auto result = OfficeDocument::Open(bytes.Value());
  return result.Succeeded() && result->Format() == doc.Format() && check(result.Value());
}

bool CheckWord() {
  auto doc = OfficeDocument::CreateWord("Report");
  if (!doc.AppendParagraph("Quarterly results")) return false;
  return RoundTrip(doc, [](const OfficeDocument& saved) {
    const auto* word = saved.AsWord();
    return word && !word->blocks.empty() && word->blocks.back().paragraph.PlainText() == "Quarterly results";
  });
}

bool CheckSpreadsheet() {
  OfficeController ctrl(OfficeDocument::CreateWorkbook());
  const auto grid = ctrl.Spreadsheet();
  if (!grid.EditCell(1, 1, "10") || !grid.EditCell(2, 1, "20") || !grid.EditCell(3, 1, "=SUM(A1:A2)")) {
    return false;
  }
  return RoundTrip(*ctrl.Document(), [](const OfficeDocument& saved) {
    const auto* book = saved.AsWorkbook();
    if (!book || book->sheets.empty()) return false;
    const auto* total = book->sheets.front().CellAt(3, 1);
    return total && !total->formula.empty() && total->numeric_value == 30;
  });
}

bool CheckPresentation() {
  auto doc = OfficeDocument::CreatePresentation("Report");
  if (!doc.AddSlide("Summary", "Results")) return false;
  return RoundTrip(doc, [](const OfficeDocument& saved) {
    const auto* deck = saved.AsPresentation();
    return deck && deck->slides.size() == 2 && deck->slides.back().title == "Summary";
  });
}

} // namespace

int main() {
  const bool word = CheckWord();
  const bool sheet = CheckSpreadsheet();
  const bool slides = CheckPresentation();
  if (!word) std::cerr << "DOCX round trip failed\n";
  if (!sheet) std::cerr << "XLSX formula round trip failed\n";
  if (!slides) std::cerr << "PPTX round trip failed\n";
  return word && sheet && slides ? 0 : 1;
}
