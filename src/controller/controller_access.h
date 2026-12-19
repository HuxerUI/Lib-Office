#pragma once

#include <cstddef>
#include <cstdint>
#include <memory>
#include <span>
#include <unordered_map>

#include <huxerui/event.h>
#include <huxerui/text_input.h>
#include <huxerui/office/controller.h>

namespace huxerui::office::internal {

enum class WordRulerHandle {
  LeftMargin, RightMargin, TopMargin, BottomMargin, FirstLine, LeftIndent, RightIndent,
};

enum class SlideTextToggle { None, Bold, Italic, Underline, Bullets };

struct SlideTextStyle {
  OfficeRun run;
  ParagraphAlign align = ParagraphAlign::Left;
  bool bullets = false;
};

struct SlideTextEdit {
  std::size_t slide = 0;
  std::size_t element = 0;
  std::optional<std::pair<std::size_t, std::size_t>> cell;
  TextSelection selection;
  std::optional<OfficeRun> typing_style;

  bool operator==(const SlideTextEdit&) const = default;
};

enum class CellEditSource { FormulaBar, Grid, Overwrite };

struct CellEditBuffer {
  TextEditingValue value;
  std::optional<TextEditingValue> before_composition;
  std::optional<TextRange> composition_target;
  std::vector<OfficeRun> rich_runs;
  OfficeRun base_style;
  std::optional<OfficeRun> typing_style;
  bool overwrites_rich_text = false;

  const TextEditingValue& Confirmed() const {
    return before_composition ? *before_composition : value;
  }

  void Update(TextEditingValue next, std::optional<TextRange> target = {});

  std::vector<OfficeRun> PreviewRuns() const;
};

struct CellEditSession : CellEditBuffer {
  std::size_t sheet = 0;
  CellPosition position;
  std::string original_text;
  std::vector<OfficeRun> original_runs;
  std::vector<CellEditBuffer> undo;
  std::vector<CellEditBuffer> redo;
  bool original_string = false;
  bool in_grid = false;
  bool pick_references = false;

  bool Changed() const {
    return overwrites_rich_text || Confirmed().text != original_text || rich_runs != original_runs;
  }

  bool Publish(CellEditBuffer next);

  bool CanStep(bool forward) const;

  bool Step(bool forward);

  bool CanFormat() const;

  OfficeRun ActiveStyle() const;
};

// A contiguous body range, one table cell or one text box. Separators between spans are structural.
struct WordEditSpan {
  WordPosition first;
  WordPosition last;
  std::size_t row = 0;
  std::size_t col = 0;

  bool Empty() const { return first.block == last.block && first.utf16 == last.utf16; }
};

std::vector<WordEditSpan> ResolveWordRange(const WordDocument& word, const WordSelection& selection);

OfficeRun WordRangeStyle(const WordDocument& word, std::span<const WordEditSpan> spans,
                         const std::optional<OfficeRun>& pending);

// Keep the exact content and session identity until the destination confirms the write.
struct SaveSnapshot {
  std::shared_ptr<const OfficeDocument> document;
  std::uint64_t document_id;
  std::uint64_t version;
  std::string password;
};

struct ControllerAccess {
  static std::string ReadWordSelectionText(const OfficeController& ctrl);

  static const std::optional<SlideTextEdit>& SlideEdit(const OfficeController& ctrl);

  static void SetSlideEdit(const OfficeController& ctrl, std::optional<SlideTextEdit> edit);

  static const std::vector<OfficeParagraph>* SlideParagraphs(const OfficeController& ctrl);

  static bool ReplaceSlideText(const OfficeController& ctrl, TextRange range, std::string_view text,
                               bool soft_break = false, bool typing = false, bool rich = false);

  static bool EditSlideNotes(const OfficeController& ctrl, std::size_t slide, const TextEditingValue& value, TextRange target);

  static SlideTextStyle ActiveSlideStyle(const OfficeController& ctrl);

  static bool FormatSlideText(const OfficeController& ctrl, SlideTextToggle toggle,
                              const SlideElementStyle& style = {});

  static void BindEvents(const OfficeController& ctrl, EventEmitter events);

  static void ActivateLink(const OfficeController& ctrl, std::string_view target);

  static void SelectOutline(const OfficeController& ctrl, std::size_t block_index);

  static std::shared_ptr<const OfficeDocument> SharedDoc(const OfficeController& ctrl);

  static void LoadDocument(const OfficeController& ctrl, OfficeDocument doc, std::string name,
                           std::string password, bool recovered);

  static SaveSnapshot BeginSave(const OfficeController& ctrl);

  // Returns false if a different document has since been loaded into this controller.
  static bool FinishSave(const OfficeController& ctrl, const SaveSnapshot& snapshot, std::string saved_name = {});

  static std::shared_ptr<const std::unordered_map<std::uint32_t, std::size_t>>
  SheetRowLookup(const OfficeController& ctrl, std::size_t sheet_index);

  static const CellEditSession* CellEdit(const OfficeController& ctrl);

  static void UpdateCellEdit(const OfficeController& ctrl, TextEditingValue value,
                             CellEditSource source = CellEditSource::FormulaBar, bool pick_references = true);

  static void PublishCellEdit(const OfficeController& ctrl, CellEditBuffer next);

  static bool CanStepHistory(const OfficeController& ctrl, bool redo);

  static bool StepHistory(const OfficeController& ctrl, bool redo);

  static bool HandleCellEditKey(const OfficeController& ctrl, const KeyEvent& event);

  static bool CellEditValid(const OfficeController& ctrl);

  static bool CommitCellEdit(const OfficeController& ctrl);

  static void CancelCellEdit(const OfficeController& ctrl);

  static std::uint64_t CellEditRevision(const OfficeController& ctrl);

  static std::shared_ptr<const OfficeDocument> SnapshotWithCellEdit(const OfficeController& ctrl);

  static std::uint64_t MetaRevision(const OfficeController& ctrl);

  static std::uint64_t DocRevision(const OfficeController& ctrl);

  static std::uint64_t UiRevision(const OfficeController& ctrl);

  static void SetWordSelection(const OfficeController& ctrl, const WordSelection& selection, TextAffinity affinity);

  static TextAffinity WordAffinity(const OfficeController& ctrl);

  // The edit target may differ from the selection that undo should restore.
  static bool ReplaceWordRange(const OfficeController& ctrl, const WordSelection& selection,
                               std::string_view replacement, bool rich = false);

  static bool EditRunningText(const OfficeController& ctrl, HeaderFooterVariant variant, bool footer,
                              const TextEditingValue& value, TextRange target);

  static void SetWordRulerValue(const OfficeController& ctrl, WordRulerHandle handle, std::size_t section, double value);

  static void SetWordPageMetrics(const OfficeController& ctrl, std::size_t active_page, std::size_t total_pages);
};

} // namespace huxerui::office::internal
