# Lib-Office

Lib-Office provides C++20 OOXML (DOCX, XLSX, and PPTX) high-fidelity parsing,
streaming worksheet access, structured export, round-trip package generation,
vector printing, and interactive WPS/Office-grade document views for
[HuxerUI](https://github.com/HuxerUI/HuxerUI) applications and Agent/LLM pipelines.

## Download HuxerUI Office

[Download the desktop preview from GitHub Releases](https://github.com/HuxerUI/Lib-Office/releases)
to try Word, Spreadsheet, and Presentation without building the library.

| Platform | Package |
| --- | --- |
| Windows x64 | Setup `.exe` |
| macOS | `.dmg` for Apple silicon (`arm64`) or Intel (`x86_64`) |
| Linux x64 | `.AppImage` or `.deb` (GTK 4.14 or newer) |

Each release includes `SHA256SUMS.txt`. For the AppImage, make the downloaded file
executable before launching it. The Windows installer is unsigned. The macOS app
uses an ad hoc signature and is not notarized.

## Formats

| Format | Capabilities |
| --- | --- |
| Word (`.docx`) | High-fidelity DOM & round-trip writer (character/paragraph styling, superscript/subscript, shading, borders, column widths, row heights, headers/footers, footnotes/endnotes, page setup, multi-column layout, embedded media, comments, tracked changes), streaming block reader, rich interactive page/web canvas with IME, ruler margin/indent drag, table cell editing/merge/resize, image wrap modes, embedded charts, and outline sync |
| Spreadsheet (`.xlsx`) | High-fidelity DOM & round-trip writer (`styles.xml` fonts/fills/borders/numFmts/dxfs, column widths, row heights, tab colors, merged cells, AutoFilter, conditional formatting, comments, hyperlinks, defined names), constant-memory 100k+ row streaming reader, cross-sheet formula engine (`SUM`, `AVERAGE`, `IF`, `SUMIF`, `COUNTIF`, `VLOOKUP`, `XLOOKUP`, `INDEX/MATCH`, etc.), canvas-virtualized grid with draggable scrollbars, fill handle, frozen panes, hide/unhide rows/cols, multi-column sort, formula click-to-insert references, and live floating range charts |
| Presentation (`.pptx`) | High-fidelity DOM & round-trip writer (`slideMaster1`, `slideLayout1`, `theme1`, `<a:xfrm>` rotation, `<a:prstGeom>` shapes, solid fills/strokes, slide backgrounds, transitions, embedded media pictures, tables, speaker notes, slide comments), lazy slide reader, freeform stage with marquee & Shift+Click multi-select, smart snap guides, align/distribute, top rotation handle, in-place text/table editing, drag-to-reorder thumbnails, Slide Sorter, and fullscreen slideshow |

Support covers unencrypted OpenXML (ECMA-376) packages, including documents authored
by Microsoft Office, WPS Office, LibreOffice, and Google Docs. Password-protected
OOXML containers (`OLE2 EncryptedPackage`) and legacy binary Office formats
(`.doc`, `.xls`, `.ppt`) are identified during probing and opening and reported
explicitly as `OfficeErrorCode::EncryptedDocument` or
`OfficeErrorCode::LegacyBinaryFormat`.

## Installation

Use the HuxerUI SDK, CMake 3.20 or newer, and a toolchain with C and C++20 support.
Add one of the following `huxerui_use_library()` calls after `huxerui_add_app()` in
your application's `CMakeLists.txt`. Replace `my_app` with your application target.

### Pin a commit

Set `LIB_OFFICE_COMMIT` to the full 40-character Git SHA of the Lib-Office revision
you want to build.

```cmake
huxerui_use_library(my_app
    TARGET HuxerUI::Office
    URL "https://github.com/HuxerUI/Lib-Office.git"
    COMMIT "${LIB_OFFICE_COMMIT}"
)
```

### Pin a tag

Pass the plain tag name (such as `v0.2.0`) without the `refs/tags/` prefix.

```cmake
huxerui_use_library(my_app
    TARGET HuxerUI::Office
    URL "https://github.com/HuxerUI/Lib-Office.git"
    TAG "${LIB_OFFICE_TAG}"
)
```

### Use a local checkout

```cmake
huxerui_use_library(my_app
    TARGET HuxerUI::Office
    PATH "${CMAKE_CURRENT_SOURCE_DIR}/../Lib-Office"
)
```

Include `<huxerui/office.h>` to use the `huxerui::office` namespace. All public
types avoid naming collisions with `huxerui::*` so both namespaces may be imported
together without ambiguity. The first CMake configure downloads the pinned private
third-party dependencies via `FetchContent`. If your application already provides
`HuxerUI::Charts`, use a revision with `ChartPainter` support such as `d975e26`.

## Quick start

Open and parse a local OOXML document synchronously or asynchronously from a
HuxerUI `Task`. Check `Succeeded()` before accessing `Value()` or `Error()` on an
`OfficeResult`.

```cpp
#include <huxerui/office.h>

using namespace huxerui;
using namespace huxerui::office;

Task<OfficeResult<std::string>> LoadDocumentMarkdownAsync(File path) {
  auto opened = co_await OfficeDocument::OpenAsync(std::move(path));
  if (!opened.Succeeded()) {
    co_return OfficeResult<std::string>::Failure(opened.Error());
  }
  co_return OfficeResult<std::string>::Success(
      OfficeExporter::ToMarkdown(opened.Value(), {.include_frontmatter = true}));
}
```

Create, edit, recalculate formulas, and write a standards-compliant `.xlsx` file:

```cpp
OfficeResult<void> BuildRevenueWorkbook(const File& destination) {
  OfficeDocument doc = OfficeDocument::CreateWorkbook("Q4 Revenue");
  doc.SetCellInput(0, 1, 1, "Region");
  doc.SetCellInput(0, 1, 2, "Amount");
  doc.SetCellInput(0, 2, 1, "APAC");
  doc.SetCellInput(0, 2, 2, "128000");
  doc.SetCellInput(0, 3, 1, "EMEA");
  doc.SetCellInput(0, 3, 2, "94500");
  doc.SetCellInput(0, 4, 1, "Total");
  doc.SetCellInput(0, 4, 2, "=SUM(B2:B3)");
  return doc.Save(destination);
}
```

Use `OfficePackage::Probe()` to inspect format, encryption, or legacy OLE2 status
without loading document XML parts.

## Streaming large documents

Use `OfficePackage` to read individual parts, worksheet rows, Word blocks or slides.
Opening a local
`File` indexes the ZIP Central Directory directly from disk.

```cpp
OfficeResult<double> SumLargeWorksheetColumn(const File& path) {
  auto pkg = OfficePackage::Open(path);
  if (!pkg.Succeeded()) {
    return OfficeResult<double>::Failure(pkg.Error());
  }
  auto wb = pkg.Value().OpenWorkbookReader();
  if (!wb.Succeeded()) {
    return OfficeResult<double>::Failure(wb.Error());
  }

  double total = 0.0;
  auto streamed = wb.Value().StreamRows(0, [&](const SheetRow& row) {
    if (row.row_index >= 2) {
      for (const auto& cell : row.cells) {
        if (cell.col == 2 && cell.numeric_value.has_value()) {
          total += *cell.numeric_value;
        }
      }
    }
    return true; // Return false to stop early.
  });
  if (!streamed.Succeeded()) {
    return OfficeResult<double>::Failure(streamed.Error());
  }
  return OfficeResult<double>::Success(total);
}
```

- `WorkbookReader::Sheets()` lists worksheet names and visibility without parsing cell XML.
- `WorkbookReader::ReadSheet(index, SheetReadOptions)` reads a bounded row slice (`start_row`, `max_rows`).
- `WorkbookReader::StreamRows()` uses chunked ZIP inflation and incremental `<row>` parsing for constant-memory traversal.
- `WordReader::StreamBlocks()` parses the main XML part and then visits paragraphs and tables in document order.
- `PresentationReader::SlideSummaries()` and `ReadSlide(index)` load slides on demand.

## Structured export, LLM chunking, and printing

`OfficeExporter` converts documents into GitHub-Flavored Markdown, normalized UTF-8
plain text, RFC 8259 JSON, and RFC 4180 CSV:

```cpp
const std::string md = OfficeExporter::ToMarkdown(doc, {.include_frontmatter = true});
const std::string text = OfficeExporter::ToPlainText(doc);
const std::string json = OfficeExporter::ToJson(doc, {.pretty = true});
if (const auto* workbook = doc.AsWorkbook(); workbook && !workbook->sheets.empty()) {
  const std::string csv = OfficeExporter::SheetToCsv(workbook->sheets.front());
}
```

For Word documents, set `include_headers_footers` to include running content in
Markdown or plain text. Both formats include footnotes and endnotes by default.
`include_comments` controls review threads in Word, Excel and PowerPoint. It
defaults to true for Markdown and false for plain text and chunking. When enabled,
`Chunk()` and `StreamChunks()` emit one additional chunk per comment thread with
a source locator such as `xlsx:sheet=Revenue,comment=1`.

JSON includes a `media_manifest` array of asset metadata by default. Set
`JsonOptions::include_media_manifest` to false to omit it. The manifest never
contains the binary media payloads.

For large spreadsheets, `OfficeExporter::StreamCsv(reader, sheet_index, output_stream)`
streams rows directly to a HuxerUI `OutputStream`.

`DocumentChunker` produces structure-aware chunks for RAG, search indexing, and
Agent/LLM tool responses. Chunks preserve heading breadcrumbs (`H1 > H2`), repeat
table and worksheet column headers when splitting large tables, attach stable
`source_locator` references (`docx:blocks=1..4`, `xlsx:sheet=Revenue,rows=2..40`,
`pptx:slide=2`), and estimate mixed Latin/CJK token counts.

```cpp
DocumentChunker chunker({
    .max_chars = 2000,
    .overlap_chars = 160,
    .include_context_header = true,
    .repeat_table_headers = true,
});

// In-memory document chunking:
const std::vector<DocumentChunk> chunks = chunker.Chunk(doc);
const std::string payload = DocumentChunker::ToJson(chunks);

// Estimate the token count without storing all chunks.
std::size_t estimated_tokens = 0;
auto streamed = chunker.StreamChunks(package, [&](DocumentChunk chunk) {
  estimated_tokens += chunk.estimated_tokens;
  return true;
});
```

Native vector printing integrates directly with [HuxerUI::Print](https://github.com/HuxerUI/Lib-Print):
call `controller.BuildPrintableDocument()` / `BuildPrintableDocument(doc)` and
`controller.DefaultPrintOptions()` to submit paginated Word pages, spreadsheet grids,
or presentation slides to `huxerui::print::PrintService`. Each printed slide uses the
same drawing code as the slide canvas and fits within the printable area.

Word, Spreadsheet, and Presentation views render embedded bar, line, and pie charts
with [HuxerUI::Charts](https://github.com/HuxerUI/Lib-Charts). The Office document
model retains the chart data and editing state.

## Editing a document

`OfficeDocument` holds at most one Word document, workbook or presentation.
`AsWord()`, `AsWorkbook()` and `AsPresentation()` return borrowed pointers.
A format mismatch returns `nullptr`. To switch formats, create or open another
document and pass it to `OfficeController::Load()`.

Use `Word()`, `Spreadsheet()` and `Presentation()` for format-specific commands.
These handles share the session's document and history. A retained handle follows
the current document when the session loads another file.

```cpp
using namespace huxerui::office;

OfficeController session(OfficeDocument::CreateWord("Meeting notes"));
auto word = session.Word();
if (auto block = word.AddParagraph("Review budget")) {
  word.SetSelection(*block, 0, 6);
  word.ToggleBold();
  word.AddComment("Ada", "Check the latest estimate");
}

session.SetSearchQuery("estimate", {.search_comments = true});
const auto matches = session.SearchMatches();
if (!matches.empty() && matches.front().kind == SearchMatchKind::Comment) {
  session.ReplaceCurrentSearchMatch("forecast");
}

session.Load(OfficeDocument::CreateWorkbook("Budget"));
auto sheet = session.Spreadsheet();
sheet.EditCell(1, 1, "1200");
sheet.SelectRange({{1, 1}, {4, 1}});
sheet.FormatNumber(NumberFormatPreset::Currency);

session.Load(OfficeDocument::CreatePresentation("Review"));
auto slides = session.Presentation();
slides.SetTheme(SlideTheme::OfficeBlue);
slides.SetTransition(SlideTransitionEffect::Fade);
```

- Block, table cell, worksheet, slide and element indices start at zero. Worksheet rows and columns start at one. Both endpoints of a `CellRange` are inclusive.
- Word text is UTF-8. Selection offsets count UTF-16 code units, with an exclusive end offset.
- Commands that create and return an index use `std::optional<std::size_t>`. Check for `std::nullopt` before using the index. Index zero is valid.
- Commands returning `bool` report whether the edit was accepted. File and package operations use `OfficeResult<T>` for error details.

Search skips comments by default. Set `SearchOptions::search_comments` when
calling `Search()`, `SetSearchQuery()` or `ReplaceAll()` to include comment
bodies and individual replies present in the model. The search bar offers the
same toggle. A comment hit targets the message itself. If a Word comment has no
valid anchor, `SearchMatch::block_index` is empty and navigation leaves the
selection unchanged. Worksheet comments mirrored on cells are counted once.

## Interactive controller and views

Create a retained `OfficeController` inside composition with `UseOfficeController()`
and bind it to `OfficeView()` or individual modular components. `OfficeController` is
a copyable handle whose mutations automatically notify subscribed views and record
Undo/Redo snapshots.

```cpp
#include <huxerui/huxerui.h>
#include <huxerui/office.h>

using namespace huxerui;
using namespace huxerui::office;

[[huxerui::composable]]
View DocumentWorkspace() {
  auto ctrl = UseOfficeController();
  return Column {
    OfficeRibbonView(ctrl),
    OfficeSearchBar(ctrl),
    Row {
      WordOutlineView(ctrl),
      OfficeView(ctrl),
      OfficeInspectorView(ctrl),
    }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch)),
    OfficeStatusBar(ctrl),
  }.With(Grow(), CrossAlign(CrossAxisAlignment::Stretch));
}
```

### View events

Subscribe with `.On<OfficeEvents::CellEdited>(handler)` on `OfficeView` or another
Office component. Mounted components observe events for their shared controller
session. Register once per listener to avoid processing the same edit twice.
Selection and navigation events report changes. `CellEdited` carries one-based
coordinates and the original input of a single-cell edit. `DocumentChanged`
covers both single and bulk edits, including undo and redo.

`LinkActivated` passes the destination to the host on Ctrl/Command-click in the
editor or a link click during a slideshow. Validate the destination before opening
it. `OutlineSelected` carries the zero-based Word block index. Sheet and slide
indices are also zero-based.

### Composable view catalog

| Component | Purpose |
| --- | --- |
| `OfficeRibbonView(ctrl, callbacks)` | WPS/Office-style tabbed Ribbon adapting to Word, Spreadsheet, or Presentation (Home, Insert, Layout, Review, View, contextual Table/Shape tools, File menu, Print) |
| `OfficeView(ctrl, options)` | Dispatches to Word, Spreadsheet, or Presentation workspace based on loaded format |
| `WordCanvasView(ctrl, options)` | Rich Word canvas supporting `PageLayout` (A4 cards) and `WebFlow` modes, IME & run-level editing, draggable left/right margin & indent ruler, table cell editing/merge/resize, image wrap modes, editable embedded charts, tracked changes, and context menus |
| `WordOutlineView(ctrl)` | Clickable heading outline sidebar synchronized with `WordCanvasView` |
| `SpreadsheetFormulaBar(ctrl)` | Active cell coordinate box and editable `fx` formula bar with live cross-sheet recalculation and click-to-insert cell reference picking |
| `SpreadsheetGridView(ctrl, options)` | Canvas-virtualized spreadsheet grid with draggable V/H scrollbars, fill handle, frozen panes, merged cells, conditional formatting, AutoFilter, hide/unhide rows/cols, multi-column sort, wrap-text auto row height, and live floating range charts |
| `SpreadsheetTabBar(ctrl)` | Worksheet switcher with tab color, rename, duplicate, delete, and add-sheet actions |
| `SlideThumbnailListView(ctrl)` | Slide navigator with drag-to-reorder, add, duplicate, and delete controls |
| `SlideStageView(ctrl)` | Freeform slide stage with marquee & Shift+Click multi-select, smart alignment guides, align/distribute, top rotation handle, vector shapes, media, charts, in-place text & table cell editing, Slide Sorter, and presentation slideshow mode |
| `SlideNotesView(ctrl)` | Editable speaker notes pane |
| `OfficeSearchBar(ctrl)` | Live Find & Replace bar with match counter, Previous/Next jump, and Replace / Replace All |
| `OfficeStatusBar(ctrl)` | Format/dirty status, word/sheet/slide stats, spreadsheet selection `SUM`/`AVG`/`COUNT`, and zoom controls (`50%`–`300%`) |
| `OfficeInspectorView(ctrl)` | Tabbed inspector showing metadata, comments/replies, tracked-change accept/reject controls, Markdown, JSON, and LLM Chunks |

See the public headers under [include/huxerui/office](include/huxerui/office) for
complete type and option definitions.

## Architecture

The [public headers](include/huxerui/office) separate shared value types (`model.h`),
document ownership (`document.h`), session control (`controller.h`), printing (`print.h`)
and UI components (`view.h`). Each of `word/`, `spreadsheet/` and `presentation/`
provides its own `model.h` and `controller.h`.

Source files under [src](src) are organized by domain:

- **Core, Package & Parsers**: `types.cpp`, `model.cpp`, `package.cpp`, `docx_parser.cpp`, `xlsx_parser.cpp`, `pptx_parser.cpp`
- **OOXML Writers**: `writer.cpp` (shared package helpers and save dispatch), `docx_writer.cpp`, `xlsx_writer.cpp`, `pptx_writer.cpp`
- **Export, Chunking & Printing**: `export.cpp`, `print.cpp`
- **Session Controllers**: `controller.cpp` (lifecycle/undo/search/clipboard), `controller_word.cpp`, `controller_spreadsheet.cpp`, `controller_presentation.cpp`
- **Interactive Views & Surfaces**: `view.cpp`, `view_chrome.cpp`, `view_ribbon.cpp`, `view_surfaces.cpp`, `word_editor.cpp`, `spreadsheet_view.cpp`, `slide_stage.cpp`

## Limits, compatibility, and error handling

- `OpenOptions` defaults to `max_entries = 200,000` and `max_part_bytes = 128 MiB` for random-access part reads; `WorkbookReader::StreamRows()` bypasses `max_part_bytes` through chunked inflation.
- `ParseOptions::max_cells` defaults to 1,000,000 cells per worksheet or across all Word tables. Use `WorkbookReader` for larger sheets.
- `OpenOptions::wps_compatibility_mode` (enabled by default) normalizes Windows backslash ZIP/relationship paths, enables case-insensitive OPC part fallback, deduplicates `<mc:AlternateContent>` (`Choice` vs. `Fallback`), supports Chinese heading styles (`标题 1..6`) and CJK date formats (`yyyy"年"m"月"d"日"`), filters `<rPh>` phonetic runs in shared strings, and tolerates omitted row/cell `r` coordinate attributes.
- Operational failures return `OfficeResult<T>` carrying `OfficeErrorCode`, a diagnostic `message`, an optional `part_path`, and the underlying `huxerui::IoError` when an SDK I/O call fails.
- Async methods (`OpenAsync`, `ReadDocumentAsync`, `SaveAsync`) execute parsing and serialization on HuxerUI worker threads and resume on the application thread. `OfficeController` mutations should be invoked on the application thread when attached to live views.

## Platform support

| Platform | Status | Notes |
| --- | --- | --- |
| Windows | Supported | Verified with MSVC C++20 and HuxerUI desktop preview |
| macOS | Supported | Standard C/C++20, no platform-specific runtime dependencies |
| Linux | Supported | Tested on Ubuntu 24.04 with GCC 14 and GTK 4.14 |
| Android | Supported | Use `OfficePackage::OpenAsync(FileReference)` for picker documents |
| iOS | Supported | Use `OfficePackage::OpenAsync(FileReference)` for picker documents |
| Web | Supported | Use `OpenAsync(FileReference)` or in-memory `Bytes`; local paths refer to the Emscripten VFS |

## Build and test

With a configured HuxerUI SDK and matching C/C++20 toolchain, build and run CTest:

```sh
cmake -G Ninja -S . -B build -DCMAKE_BUILD_TYPE=Release -DBUILD_TESTING=ON
cmake --build build
ctest --test-dir build --output-on-failure
```

Run [Desktop tests](https://github.com/HuxerUI/Lib-Office/actions/workflows/tests.yml)
manually to check the library and UI events on Windows, both macOS architectures,
and Linux. This workflow runs independently of packaging and releases.

The test suite in [tests/office_test.cpp](tests/office_test.cpp) verifies OLE2
encryption/legacy format probing, high-fidelity DOCX/XLSX/PPTX OOXML round-trip
preservation, WPS quirks handling, 100,000-row (400,000-cell) streaming XLSX
reading/slicing/chunking, CJK cross-sheet formula recalculation, circular reference
safety, Undo/Redo history, Word/Spreadsheet/Presentation controller workflows,
malformed archive resilience, and structured exporters.

### Preview

The [preview application](examples/preview) builds a multi-tab WPS-style workstation
combining a rich Word specification, a 5,000-row virtualized financial workbook, and
a multi-slide presentation deck with Ribbon controls, outline/thumbnail sidebars,
formula bar, search bar, inspector drawer, printing, and status bar.

```sh
cd examples/preview
huxerui build windows --config debug
huxerui run windows --config debug
```

### Desktop builds and releases

The [Desktop workflow](https://github.com/HuxerUI/Lib-Office/actions/workflows/desktop.yml)
builds five installers with `huxerui package`. Run it manually to download them as
workflow artifacts without publishing a release.

Use a `vMAJOR.MINOR.PATCH` tag (for example, `v0.1.0`) to set the installer version.

- **GitHub Releases** — Publish a release or prerelease, including one saved as a
  draft. Once all four targets finish, the workflow attaches the five installers
  and `SHA256SUMS.txt` to that release. Saving a draft alone does not start a build.
- **Git** — Push a version tag to create a release automatically after packaging.
  If the release already exists, the workflow uploads the files to it instead.

Rerunning a release build replaces assets with the same filenames and preserves
the release title, notes, and prerelease status.

## Dependencies

ZIP container reading, O(1) Central Directory random access, streaming entry
decompression, and in-memory ZIP writing are provided by
[HuxerUI::Archive](https://github.com/HuxerUI/Lib-Archive) (configured for ZIP
support by default unless the consuming application already configured `Lib-Archive`),
and native vector printing is provided by [HuxerUI::Print](https://github.com/HuxerUI/Lib-Print).

Private XML and JSON dependencies are downloaded automatically via CMake
`FetchContent` with SHA256 verification and retain their upstream MIT notices.
No GPL, AGPL, or LGPL code is used.

- [HuxerUI::Archive](https://github.com/HuxerUI/Lib-Archive) (`libarchive` BSD + `zlib`)
- [HuxerUI::Charts](https://github.com/HuxerUI/Lib-Charts) (MIT)
- [HuxerUI::Print](https://github.com/HuxerUI/Lib-Print) (MIT)
- [pugixml 1.15](https://github.com/zeux/pugixml/blob/v1.15/LICENSE.md) (MIT)
- [nlohmann/json 3.12.0](https://github.com/nlohmann/json/blob/v3.12.0/LICENSE.MIT) (MIT)

## License

MIT License. See [LICENSE](LICENSE).
