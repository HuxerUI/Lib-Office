# Lib-Office

Lib-Office is a C++20 library for reading, editing, and writing DOCX, XLSX, and PPTX files in
[HuxerUI](https://github.com/HuxerUI/HuxerUI) applications. You can process documents without a window,
stream rows from a large workbook, or embed an editor with undo, search, and printing.

Applications link `HuxerUI::Office`, include [`<huxerui/office.h>`](include/huxerui/office.h), and use the
`huxerui::office` namespace.

[Download the desktop preview](https://github.com/HuxerUI/Lib-Office/releases/latest) ·
[Browse the sample application](examples/preview/src/app.cpp) ·
[Explore the public API](include/huxerui/office)

## Integration

Use the HuxerUI SDK, CMake 3.20 or later, and a toolchain with C and C++20 support. Add the following
after `huxerui_add_app()` in your application's `CMakeLists.txt`. Replace `my_app` with your application target.

```cmake
huxerui_use_library(my_app
    TARGET HuxerUI::Office
    URL "https://github.com/HuxerUI/Lib-Office.git"
    TAG "v0.2.0"
)
```

Choose an existing [release tag](https://github.com/HuxerUI/Lib-Office/releases) or replace `TAG "v0.2.0"`
with `COMMIT "${LIB_OFFICE_COMMIT}"` and set `LIB_OFFICE_COMMIT` to a full 40-character Git SHA.

For a local checkout beside your application, use this call instead.

```cmake
huxerui_use_library(my_app
    TARGET HuxerUI::Office
    PATH "${CMAKE_CURRENT_SOURCE_DIR}/../Lib-Office"
)
```

CMake reuses compatible HuxerUI targets already provided by the application and fetches missing dependencies
at pinned revisions. See [Dependencies](#dependencies) for the required components.

## Quick start

### Embed an editor

Use `UseOfficeController()` inside composition to retain a session across UI updates. Register
`huxerui::office::Install` once in `AppOptions::application_hooks` for printing and media playback.
This application opens an editable Word document.

```cpp
#include <huxerui/huxerui.h>
#include <huxerui/office.h>

using namespace huxerui;
using namespace huxerui::office;

View App() {
  auto session = UseOfficeController();
  if (!session.HasDocument()) {
    session.Load(OfficeDocument::CreateWord("Meeting notes"));
  }

  return Column {
    OfficeRibbonView(session),
    OfficeView(session),
    OfficeStatusBar(session),
  }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}

const Application application{
    App,
    {.application_hooks = {huxerui::office::Install}},
};
```

`OfficeView` selects the workspace from the loaded document. Try `CreateWorkbook("Budget")` or
`CreatePresentation("Review")` in the same example. Pass `OfficeRibbonCallbacks` to `OfficeRibbonView`
to connect the File menu to your application's Open, Save As, New, and Print actions.

### Create and save a workbook

Use [`OfficeDocument`](include/huxerui/office/document.h) directly for file processing. These operations
do not require a view or an application hook. The first argument to `SetCellInput` is the zero-based
sheet index. Rows and columns start at one.

```cpp
#include <huxerui/office.h>

using namespace huxerui::office;

OfficeResult<void> WriteBudget(const huxerui::File& destination) {
  auto book = OfficeDocument::CreateWorkbook("Budget");
  book.SetCellInput(0, 1, 1, "Item");
  book.SetCellInput(0, 1, 2, "Amount");
  book.SetCellInput(0, 2, 1, "Travel");
  book.SetCellInput(0, 2, 2, "1200");
  book.SetCellInput(0, 3, 1, "Supplies");
  book.SetCellInput(0, 3, 2, "300");
  book.SetCellInput(0, 4, 1, "Total");
  book.SetCellInput(0, 4, 2, "=SUM(B2:B3)");
  return book.Save(destination);
}
```

Save to a file such as `budget.xlsx` or call `SaveToBytes()` to obtain the OOXML package in memory.
`Save()` writes the document's current format. Changing the file extension does not convert formats.

### Open an existing document

Call `OpenAsync()` from a HuxerUI task with a local `File` or a `FileReference` from a file picker.
Use the reference directly for provider-owned files on Android, iOS, and the web. The following
example keeps the current document open if reading or parsing the new file fails.

```cpp
#include <huxerui/office.h>

#include <utility>

using namespace huxerui;
using namespace huxerui::office;

Task<OfficeResult<void>> OpenInEditor(OfficeController session, FileReference file) {
  auto result = co_await OfficeDocument::OpenAsync(std::move(file));
  if (!result.Succeeded()) {
    co_return OfficeResult<void>::Failure(std::move(result).Error());
  }
  session.Load(std::move(result).Value());
  co_return OfficeResult<void>::Success();
}
```

For synchronous processing, `OfficeDocument::Open()` accepts a `File` or a byte span. After checking
`Succeeded()`, use `result->Format()` to inspect a member or `std::move(result).Value()` to transfer
the whole document. On failure, `Error()` provides an `OfficeErrorCode`, a message, and the affected
package part or underlying I/O error when available.

## Editing sessions

[`OfficeController`](include/huxerui/office/controller.h) owns the active document, edit history, search
results, and view state. Copies share a session. Use `CreateSession()` for independent tabs, and
`RunTransaction()` to group multiple edits into a single atomic undoable step with automatic rollback on
failure or exception. `Load()` replaces the document and clears undo and redo history. Reacquire the
borrowed pointer from `Document()` after edits, undo, redo, or loading another file. Update sessions
attached to views on the application thread. Use `session.SaveAsync(destination)` to save on a worker thread.

| Format | Editing commands & capabilities | Views |
| --- | --- | --- |
| Word (`.docx`) | [`Word()`](include/huxerui/office/word/controller.h) for rich paragraphs, Markdown-to-Word construction (`OfficeDocument::CreateWordFromMarkdown` via `HuxerUI::Markdown`), OOXML `<w:lvlText>` multi-level & CJK/Roman/Alpha numbering, interactive `<w:sdt>` Content Controls (CheckBox/DropDown/DatePicker/PlainText), floating `WordShape` wrap/offsets, Mail Merge (`MERGEFIELD` + CSV batch + combined PDF), dynamic fields (`DATE`/`TITLE`/`AUTHOR`/`NUMWORDS`/`UpdateAllFields`), named styles, 1–4 multi-column sections, page-bottom footnotes & flowing endnotes, tables & nested tables, OMML/LaTeX 2D equations, TOC/captions/cross-references, comments, tracked changes, and Myers diff compare | `WordCanvasView`, `WordOutlineView` |
| Excel (`.xlsx`) | [`Spreadsheet()`](include/huxerui/office/spreadsheet/controller.h) for formulas (`SUBTOTAL`, `REGEXMATCH`/`REGEXEXTRACT`/`REGEXREPLACE`, `LAMBDA`/`MAP`/`REDUCE`/`SCAN`/`BYROW`/`BYCOL`, `OFFSET`, `VSTACK`/`HSTACK`, `TAKE`/`DROP`, `CHOOSECOLS`/`CHOOSEROWS`, `TOCOL`/`TOROW`, `XLOOKUP`, `FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`, `LET`, `XIRR`/`XNPV`, `CORREL`, `FORECAST.LINEAR`), `Worksheet::FormulaPrecedents`/`FormulaDependents` & Ribbon trace arrows, live colored formula reference highlights, structured tables (`Ctrl+T` / `xl/tables/table*.xml` + automatic `SUBTOTAL` totals row), Doughnut/Radar/Combo charts with data labels & OLS trendlines, multi-value column filter checklist, row/column outline grouping, interactive PivotTables & slicers, full conditional formatting (`DataBar`/`ColorScale`/`IconSet`/`TopN`/`BottomN`/`AboveAverage`/`TextContains`/`DuplicateValues`/`Formula`), sparklines, defined names, data validation, and freeze panes | `SpreadsheetGridView`, `SpreadsheetFormulaBar`, `SpreadsheetTabBar` |
| PowerPoint (`.pptx`) | [`Presentation()`](include/huxerui/office/presentation/controller.h) for slides, real Morph transition interpolation (`Slide::InterpolateMorph`), cross-slide background audio HUD (`auto_play`/`loop`/`play_across_slides`), multi-layout Slide Master (`slideLayout*.xml`) & visual Slide Master edit mode, picture cropping (`SetElementCrop`), angled linear gradients (`<a:lin>`), snapping auto-rerouting `<p:cxnSp>` connectors (`stCxn`/`endCxn`), live slideshow `Lib-Media` audio/video playback, full Slide Master `<p:txStyles>` & placeholder inheritance, stage animation timeline playback preview & motion paths, editable SmartArt (5 auto-layouts), shapes, tables, charts, speaker notes, presenter mode with scrollable zoomable notes & ink annotations, and transitions | `SlideStageView`, `SlideThumbnailListView`, `SlideNotesView` |

The three command handles follow the session when a new document is loaded. Use `AsWord()`,
`AsWorkbook()`, or `AsPresentation()` on the document to inspect its model. Each returns `nullptr`
when the format does not match.

- Block, table cell, sheet, slide, and element indices start at zero. Spreadsheet ranges include both endpoints.
- Word text uses UTF-8. Selection offsets count UTF-16 code units and exclude the end position.
- Commands that return `std::optional<std::size_t>` can return index zero. Check the optional before dereferencing it.
- Set `SearchOptions::search_comments` to include comment bodies and replies in search and replace.
  `OfficeSearchBar` exposes the same option.

### View events

Attach a handler to one mounted view per session with `.On<OfficeEvents::DocumentChanged>(handler)`.
`DocumentChanged` covers edits, undo, and redo. `CellEdited` reports the row, column, and original input
for a single-cell edit. `LinkActivated` passes the destination to the host application for handling.

Use `CellSelected`, `SheetChanged`, `SlideChanged`, and `OutlineSelected` to follow selection and navigation.
Handlers run on the application thread. Copy borrowed strings and selections if you keep them after the
callback. See [`OfficeEvents` and view options](include/huxerui/office/view.h) for signatures and examples.

## Reading large files

[`OfficePackage`](include/huxerui/office/package.h) indexes the ZIP directory of a local file and reads
package metadata. Use a format-specific reader to access only the content you need.

| Reader | Access pattern |
| --- | --- |
| `OpenWordReader()` | `StreamBlocks()` parses the main XML part, then visits paragraphs and tables in document order. |
| `OpenWorkbookReader()` | `Sheets()` lists worksheets. `ReadSheet()` reads a row range. `StreamRows()` decompresses worksheet XML incrementally. |
| `OpenPresentationReader()` | `SlideSummaries()` lists slides. `ReadSlide(index)` loads a slide with its notes and comments on demand. |

The following function sums the numeric inputs in column B of the first sheet. It skips the header
and formula cells so the total in the budget example is counted only once.

```cpp
#include <huxerui/office.h>

using namespace huxerui::office;

OfficeResult<double> SumAmounts(const huxerui::File& path) {
  auto package = OfficePackage::Open(path);
  if (!package.Succeeded()) return OfficeResult<double>::Failure(package.Error());

  auto reader = package->OpenWorkbookReader();
  if (!reader.Succeeded()) return OfficeResult<double>::Failure(reader.Error());

  double total = 0;
  auto result = reader->StreamRows(0, [&](const SheetRow& row) {
    if (row.row_index == 1) return true;
    for (const auto& cell : row.cells) {
      if (cell.col == 2 && cell.formula.empty() && cell.numeric_value) {
        total += *cell.numeric_value;
      }
    }
    return true;
  });
  if (!result.Succeeded()) return OfficeResult<double>::Failure(result.Error());
  return OfficeResult<double>::Success(total);
}
```

Return `false` from the callback to stop early. Copy any row data you need after the callback returns.
The reader retains shared strings and formatting data in memory. Keep the source file unchanged while
the package or its readers are in use.

For interactive previews, `OfficeController::LoadStreamingPackage()` builds a working snapshot with a
250,000-cell limit per sheet or across Word tables. Use `StreamRows()` to process the entire worksheet
when it exceeds that limit.

## Export and printing

| Task | Public API |
| --- | --- |
| Extract text or structured data | [`OfficeExporter`](include/huxerui/office/export.h) provides `ToMarkdown()`, `ToPlainText()`, and `ToJson()`. |
| Export PDF, handouts, and slide PNGs | `OfficeExporter::ToPdf()` produces vector PDF with CJK/OTF font subsetting, per-run rich text layout & variant rich headers/footers, bookmarks, internal/URI links, multi-column Word pages, page-bottom footnotes, Excel structured tables / conditional formatting / sparklines, Doughnut/Radar/stacked/horizontal/combo charts with linear trendlines, angled PPT gradients, and handouts via `PdfExportOptions::handout_slides_per_page` (plus `SlideToPng()`). |
| Export a worksheet | `SheetToCsv()` accepts a worksheet. `StreamCsv()` writes rows from a `WorkbookReader` to an `OutputStream`. |
| Index document content | [`DocumentChunker`](include/huxerui/office/export.h) splits a document with `Chunk()` or visits package content with `StreamChunks()`. Chunks carry source locations and estimated token counts for Agent/LLM pipelines. |
| Print a document | Pass [`BuildPrintableDocument()` and `DefaultPrintOptions()`](include/huxerui/office/print.h) to `PrintService::ShowDialogAsync()`. The controller methods use the active sheet. |

Markdown includes review comments by default. Plain text and chunking omit them unless you set
`include_comments`. JSON includes media metadata by default and omits binary payloads. Review the
[export options](include/huxerui/office/export.h) for row limits, hidden content, and speaker notes.

## Compatibility and limits

Lib-Office reads and writes Office Open XML packages (`.docx`, `.xlsx`, `.pptx`), including
password-protected ECMA-376 Agile Encrypted containers via `OpenOptions::password` and `WriteOptions::password`.
Use `OfficePackage::Probe()` to identify the container before parsing. Opening a password-protected
document without a valid password returns `EncryptedDocument`; legacy binary files (`.doc`, `.xls`, `.ppt`)
return `LegacyBinaryFormat`.

Saving updates the modeled OOXML parts while preserving unknown source OPC parts, content types, and
relationships (such as `vbaProject.bin`, custom XML parts, and unmodeled metadata) for non-destructive
round-trips. When editing files from other producers, still verify representative documents before
overwriting originals.

| [Option](include/huxerui/office/types.h) | Default | Scope |
| --- | --- | --- |
| `OpenOptions::max_entries` | 200,000 | ZIP entries per package |
| `OpenOptions::max_part_bytes` | 128 MiB | Uncompressed size of one random-access part. `StreamRows()` bypasses this limit for worksheet XML. |
| `ParseOptions::max_cells` | 1,000,000 | Per worksheet or across Word tables. Exceeding the limit can produce a partial model. |
| `OpenOptions::wps_compatibility_mode` | `true` | Tolerates path separators and part name casing used by some OOXML producers. |

## Dependencies

[CMakeLists.txt](CMakeLists.txt) pins [Archive](https://github.com/HuxerUI/Lib-Archive) for ZIP I/O,
[Charts](https://github.com/HuxerUI/Lib-Charts) for chart rendering,
[Markdown](https://github.com/HuxerUI/Lib-Markdown) for the inspector and Markdown-to-Word import,
[Media](https://github.com/HuxerUI/Lib-Media) for embedded video, and
[Print](https://github.com/HuxerUI/Lib-Print) for system printing. If you supply your own targets,
enable ZIP support in Archive and the Markdown view, and use a Charts revision that provides `ChartPainter`.

The [private permissive-licensed dependencies](cmake/OfficeDependencies.cmake) (zero GPL/AGPL) are:
- [pugixml 1.15](https://github.com/zeux/pugixml/tree/v1.15) (MIT) — XML DOM & serialization
- [nlohmann/json 3.12.0](https://github.com/nlohmann/json/tree/v3.12.0) (MIT) — JSON export
- [mbedTLS 3.6.8 LTS](https://github.com/Mbed-TLS/mbedtls/releases/tag/mbedtls-3.6.8) (Apache-2.0) — ECMA-376 Agile Encryption (`mbedcrypto`)
- [HarfBuzz 11.0.1](https://github.com/harfbuzz/harfbuzz/releases/tag/11.0.1) (MIT) — CJK/OTF/TTF PDF font subsetting
- [MicroTeX](https://github.com/NanoMichael/MicroTeX) (MIT) + [tinyxml2 11.0.0](https://github.com/leethomason/tinyxml2) (Zlib) — 2D OMML/LaTeX math layout
- [PCRE2 10.49](https://github.com/PCRE2Project/pcre2/releases/tag/pcre2-10.49) (BSD-3) — UTF-8 regex search, replace, and Excel `REGEX*` functions with ReDoS limits
- [rapidcsv 9.09](https://github.com/d99kris/rapidcsv) (BSD-3) — RFC 4180 CSV/TSV import
- [dtl 1.21](https://github.com/cubicdaiya/dtl) (BSD-3) — Myers O(ND) Word document comparison
- [stb_image / stb_image_write](https://github.com/nothings/stb) (MIT/Public Domain) — PDF image XObjects & PNG slide rendering

## Desktop preview

[HuxerUI Office](examples/preview) is a sample application with multiple document tabs, Light/Dark/EyeCare
chrome synchronization, unsaved-change protection, auto-recovery drafts, `.docx`/`.xlsx`/`.pptx`/`.docm`/`.xlsm`/`.pptm`/`.csv`/`.tsv`/`.md`
file opening and drag-and-drop, a ribbon, search, printing, and an inspector. [GitHub Releases](https://github.com/HuxerUI/Lib-Office/releases)
provides the installers and [`SHA256SUMS.txt`](https://github.com/HuxerUI/Lib-Office/releases/latest/download/SHA256SUMS.txt).

| Platform | Download | Notes |
| --- | --- | --- |
| Windows x64 | [Setup](https://github.com/HuxerUI/Lib-Office/releases/latest/download/HuxerUI-Office-windows-x86_64.exe) | The installer is unsigned. |
| macOS | [Apple silicon](https://github.com/HuxerUI/Lib-Office/releases/latest/download/HuxerUI-Office-macos-arm64.dmg) · [Intel](https://github.com/HuxerUI/Lib-Office/releases/latest/download/HuxerUI-Office-macos-x86_64.dmg) | The app uses an ad hoc signature and is not notarized. |
| Linux x64 | [AppImage](https://github.com/HuxerUI/Lib-Office/releases/latest/download/HuxerUI-Office-linux-x86_64.AppImage) · [Debian package](https://github.com/HuxerUI/Lib-Office/releases/latest/download/HuxerUI-Office-linux-x86_64.deb) | Requires GTK 4.14 or later. Make the AppImage executable before launching it. |

To run the sample from source, replace `windows` with `macos` or `linux` for your host.

```sh
cd examples/preview
huxerui run windows --build-system cmake --config debug
```

## Build and test

Run these commands from the repository root with the HuxerUI SDK and Ninja available.
The [desktop toolchain setup](.github/actions/setup-desktop/action.yml) lists the SDK version
and Linux development packages used in CI.

```sh
cmake -S . -B build -G Ninja -DCMAKE_BUILD_TYPE=Release -DBUILD_TESTING=ON
cmake --build build
ctest --test-dir build --output-on-failure
```

The [Catch2 v3 test suite](tests) covers OOXML round-trip fidelity, formula evaluation, compatibility
corpora, adversarial fuzzing, scale benchmarks, concurrency, and export. CMake adds headless UI interaction tests when
`HuxerUI::testing` is available. [Desktop tests](https://github.com/HuxerUI/Lib-Office/actions/workflows/tests.yml)
runs automatically on every push to `main` and pull request across Windows (Release & Debug), macOS (ARM64 & Intel), and Linux. The separate [Desktop workflow](https://github.com/HuxerUI/Lib-Office/actions/workflows/desktop.yml)
packages the preview on manual runs and publishes installers when you push a `vMAJOR.MINOR.PATCH` tag
or publish a GitHub release.

## License

[MIT](LICENSE).
