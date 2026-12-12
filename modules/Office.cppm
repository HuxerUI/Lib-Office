// C++20/23 Module interface for HuxerUI Lib-Office.

module;

#include <typeinfo>
#include <huxerui/office.h>

export module Office;

export import huxerui;

export namespace huxerui::office {
  using huxerui::office::BlockKind;
  using huxerui::office::CellAddress;
  using huxerui::office::CellSelection;
  using huxerui::office::CellValueType;
  using huxerui::office::ChunkOptions;
  using huxerui::office::CsvOptions;
  using huxerui::office::DefinedName;
  using huxerui::office::DocumentBlock;
  using huxerui::office::DocumentChunk;
  using huxerui::office::DocumentChunker;
  using huxerui::office::DocumentFormat;
  using huxerui::office::DocumentMetadata;
  using huxerui::office::DocumentProducer;
  using huxerui::office::DocumentStats;
  using huxerui::office::ErrorCodeName;
  using huxerui::office::Footnote;
  using huxerui::office::FormatName;
  using huxerui::office::HeaderFooter;
  using huxerui::office::JsonOptions;
  using huxerui::office::ListInfo;
  using huxerui::office::MarkdownOptions;
  using huxerui::office::MediaAsset;
  using huxerui::office::MergedRange;
  using huxerui::office::OfficeCell;
  using huxerui::office::OfficeComment;
  using huxerui::office::OfficeController;
  using huxerui::office::OfficeDocument;
  using huxerui::office::OfficeError;
  using huxerui::office::OfficeErrorCode;
  using huxerui::office::OfficeEvents;
  using huxerui::office::OfficeExporter;
  using huxerui::office::OfficeInspectorView;
  using huxerui::office::OfficePackage;
  using huxerui::office::OfficeParagraph;
  using huxerui::office::OfficeResult;
  using huxerui::office::OfficeRibbonView;
  using huxerui::office::OfficeRun;
  using huxerui::office::OfficeSearchBar;
  using huxerui::office::OfficeStatusBar;
  using huxerui::office::OfficeTable;
  using huxerui::office::OfficeTableCell;
  using huxerui::office::OfficeTableRow;
  using huxerui::office::OfficeView;
  using huxerui::office::OfficeViewOptions;
  using huxerui::office::OpenOptions;
  using huxerui::office::OutlineItem;
  using huxerui::office::PageSetup;
  using huxerui::office::ParagraphAlign;
  using huxerui::office::ParseOptions;
  using huxerui::office::PlainTextOptions;
  using huxerui::office::Presentation;
  using huxerui::office::PresentationReader;
  using huxerui::office::PresentationViewOptions;
  using huxerui::office::ProbeResult;
  using huxerui::office::ProducerInfo;
  using huxerui::office::ProducerName;
  using huxerui::office::SearchMatch;
  using huxerui::office::SearchOptions;
  using huxerui::office::SelectionMetrics;
  using huxerui::office::SheetReadOptions;
  using huxerui::office::SheetRow;
  using huxerui::office::SheetSummary;
  using huxerui::office::SheetVisibility;
  using huxerui::office::Slide;
  using huxerui::office::SlideElement;
  using huxerui::office::SlideElementKind;
  using huxerui::office::SlideNotesView;
  using huxerui::office::SlideStageView;
  using huxerui::office::SlideSummary;
  using huxerui::office::SlideThumbnailListView;
  using huxerui::office::SpreadsheetFormulaBar;
  using huxerui::office::SpreadsheetGridView;
  using huxerui::office::SpreadsheetTabBar;
  using huxerui::office::SpreadsheetViewOptions;
  using huxerui::office::TrackedChange;
  using huxerui::office::UseOfficeController;
  using huxerui::office::WordCanvasView;
  using huxerui::office::WordDocument;
  using huxerui::office::WordLayoutMode;
  using huxerui::office::WordOutlineView;
  using huxerui::office::WordReader;
  using huxerui::office::WordViewOptions;
  using huxerui::office::Workbook;
  using huxerui::office::WorkbookReader;
  using huxerui::office::Worksheet;
  using huxerui::office::WriteOptions;
}
