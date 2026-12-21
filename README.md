# Lib-Office & ClearOffice (清办)

**Lib-Office** (`HuxerUI::Office`) is a native, zero-GPL C++20 office suite engine and embeddable UI kit for reading, editing, rendering, and writing **DOCX**, **XLSX**, and **PPTX** documents in [HuxerUI](https://github.com/HuxerUI/HuxerUI) applications.

This repository also ships **ClearOffice / 清办** ([`examples/clear_office`](examples/clear_office)) — a cross-platform native office suite built directly on `HuxerUI::Office` with prebuilt packages for Windows, macOS, Linux, and Android.

[Download ClearOffice](https://github.com/HuxerUI/Lib-Office/releases/latest) ·
[ClearOffice Source](examples/clear_office/src/app.cpp) ·
[Public C++20 API](include/huxerui/office) ·
[MIT License](LICENSE)

## Showcase

In [ClearOffice](examples/clear_office), changing the Q4 forecast in cell **E4** from 212,000 to 324,000 updates the annual total in **F4** from 700,500 to 812,500. The data bars, growth rates, and sparklines update with it.

![Editing a quarterly forecast in Financials.xlsx and inspecting the recalculated SUM formula](docs/showcase/forecast.webp)

| DOCX · Document outline and table of contents | PPTX · Slide thumbnails, chart, and speaker notes |
| :---: | :---: |
| [![Spec.docx with its navigation pane open beside the first page](docs/showcase/document.png)](docs/showcase/document.png) | [![Roadmap.pptx showing a slide with a dual-axis chart and speaker notes](docs/showcase/presentation.png)](docs/showcase/presentation.png) |

All three files are sample documents bundled with ClearOffice. Select either screenshot to open it at full size.

---

## Highlights

- **Three Formats, One Native Core**: Full Word (`.docx`), Excel (`.xlsx`), and PowerPoint (`.pptx`) authoring, layout, editing, printing, and vector PDF export with no WebView or external office runtime.
- **334-Function Excel Formula Engine**: DAG incremental recalculation, dynamic array spilling (`#SPILL!`, `A1#`), array constants & broadcasting, 3D cross-sheet references, structured tables, `LET`/`LAMBDA`, `XLOOKUP`/`XMATCH`, `GROUPBY`/`PIVOTBY`, `AGGREGATE`, PCRE2 `REGEX*`, financial TVM, statistical distributions, regression, and matrix algebra.
- **Commercial-Safe Licensing**: MIT-licensed library with strictly permissive dependencies (zero GPL/AGPL).
- **Non-Destructive OOXML & Security**: Preserves unmodeled OPC parts (including `vbaProject.bin` macros and custom XML) on round-trip, and supports ECMA-376 Agile AES-256 password encryption.
- **Headless & Constant-Memory Streaming**: Process documents without a UI, stream multi-hundred-MB worksheets row-by-row, or export Markdown, JSON, CSV, PNG, vector PDF, and token-estimated chunks for AI/RAG pipelines.

---

## ClearOffice / 清办

[**ClearOffice**](examples/clear_office) (**清办**) is a multi-tab cross-platform office suite powered by `HuxerUI::Office`:

- Multi-document tab bar with drag-and-drop and direct open for `.docx`, `.xlsx`, `.pptx`, `.docm`, `.xlsm`, `.pptm`, `.csv`, `.tsv`, `.md`, and `.markdown`
- Unified Light / Dark / EyeCare themes, Ribbon toolbar, Formula Bar with live reference highlighting & autocomplete, Search & Replace, Outline, Inspector (Markdown / JSON / LLM chunks), and native OS printing
- Password prompts for encrypted OOXML packages and confirmation before closing a tab with unsaved changes

### Saving and recovery

`Ctrl+S` saves a writable Office document back to its original location, including a document provider that exposes no local path. For a new, recovered or read-only document, ClearOffice opens the save dialog. CSV and TSV imports save as `.xlsx` and Markdown imports save as `.docx`, preserving the source files.

`Ctrl+Shift+S` opens Save As. When the picker returns the saved file, ClearOffice renames the tab and directs subsequent saves to that file. Cancellation or failure leaves the current name, destination and unsaved edits intact. If the picker returns no destination or a read-only reference, the next save asks for a destination again.

Each tab writes its own recovery draft after two seconds without edits. On restart, ClearOffice offers the drafts one at a time. Restoring a draft opens a separate tab and keeps the draft on disk until you save or explicitly discard it. Protected drafts require the original password.

### Download

Prebuilt installers and [`SHA256SUMS.txt`](https://github.com/HuxerUI/Lib-Office/releases/latest/download/SHA256SUMS.txt) are published on [GitHub Releases](https://github.com/HuxerUI/Lib-Office/releases):

| Platform | Package | Notes |
| --- | --- | --- |
| Windows x64 | [Installer (`.exe`)](https://github.com/HuxerUI/Lib-Office/releases/latest/download/ClearOffice-windows-x86_64.exe) | Unsigned installer |
| macOS Apple Silicon | [Disk Image (`.dmg`)](https://github.com/HuxerUI/Lib-Office/releases/latest/download/ClearOffice-macos-arm64.dmg) | Ad-hoc signed, not notarized |
| macOS Intel | [Disk Image (`.dmg`)](https://github.com/HuxerUI/Lib-Office/releases/latest/download/ClearOffice-macos-x86_64.dmg) | Ad-hoc signed, not notarized |
| Linux x64 | [AppImage](https://github.com/HuxerUI/Lib-Office/releases/latest/download/ClearOffice-linux-x86_64.AppImage) · [Debian (`.deb`)](https://github.com/HuxerUI/Lib-Office/releases/latest/download/ClearOffice-linux-x86_64.deb) | Requires GTK 4.14+ |
| Android arm64 | [APK (`.apk`)](https://github.com/HuxerUI/Lib-Office/releases/latest/download/ClearOffice-android-arm64-v8a.apk) | Debug-signed APK (arm64-v8a) |

### Run from Source

To build ClearOffice and run its save tests, use a [HuxerUI source checkout](https://github.com/HuxerUI/HuxerUI) or SDK that provides `Task<SaveFileResult>` as the return type of `FilePicker::SaveFileAsync()`.

Replace `windows` with `macos`, `linux`, or `android` for your target platform:

```sh
cd examples/clear_office
huxerui run windows --build-system cmake --config release
```

---

## Core Capabilities

### Word (`.docx`)

- **Rich Layout & Typography**: Multi-page flow, 1–4 column sections, named styles, paragraph/run formatting, tab stops, variant headers/footers (first/odd/even), page-bottom footnotes, and flowing endnotes.
- **Tables, Equations & Objects**: Tables with cell merge, borders, shading, repeating headers, and nested tables; 2D OMML/LaTeX equations via MicroTeX; floating shapes with text wrapping; inline images and embedded video.
- **Structured & Enterprise Authoring**: Multi-level OOXML `<w:lvlText>` numbering (including CJK/Roman/Alpha), interactive `<w:sdt>` Content Controls (CheckBox, DropDown, DatePicker, PlainText), dynamic fields (`DATE`, `TITLE`, `AUTHOR`, `NUMWORDS`), TOC, captions, cross-references, Mail Merge (`MERGEFIELD` + CSV batch + combined PDF), comments, tracked changes, Myers diff comparison, and Markdown-to-Word import (`OfficeDocument::CreateWordFromMarkdown`).
- **Views**: `WordCanvasView`, `WordOutlineView`.

### Excel (`.xlsx`)

- **334-Function Formula Engine**:
  - *Core Syntax*: DAG incremental recalc, whole-column/row references (`A:A`, `2:2`), `%` operator, error literals, array constants `{1,2;3,4}`, element-wise array broadcasting, spill ranges (`#SPILL!`, `A1#`), 3D cross-sheet references (`Q1:Q4!A1`), full structured table specifiers (`[#Headers]`, `[#Totals]`, `[#All]`, `[@Col]`), and `_xlfn.`/`_xlpm.` compatibility.
  - *Excel 365 & Lookup*: `XLOOKUP`, `XMATCH`, `FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `SEQUENCE`, `LET`, `LAMBDA`, `MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL`, `VSTACK`, `HSTACK`, `TAKE`, `DROP`, `EXPAND`, `WRAPROWS`, `WRAPCOLS`, `TOCOL`, `TOROW`, `GROUPBY`, `PIVOTBY`, `AGGREGATE`, `TEXTSPLIT`/`TEXTBEFORE`/`TEXTAFTER`, PCRE2 `REGEXMATCH`/`REGEXEXTRACT`/`REGEXREPLACE`, `FORMULATEXT`, `ADDRESS`, `SHEET`/`SHEETS`.
  - *Financial & Date/Time*: `PMT`/`PV`/`FV` (5-arg), `RATE`, `NPER`, `IPMT`, `PPMT`, `CUMIPMT`, `CUMPRINC`, `NPV`, `XNPV`, `IRR`, `XIRR`, `MIRR`, `EFFECT`, `NOMINAL`, `SLN`, `DDB`, `SYD`, `DB`, `VDB`, `FVSCHEDULE`, `WORKDAY`/`WORKDAY.INTL`, `NETWORKDAYS`/`NETWORKDAYS.INTL`, `WEEKNUM`, `ISOWEEKNUM`, `YEARFRAC`, `DAYS360`, `DATEVALUE`, `TIMEVALUE`.
  - *Statistics, Regression & Matrix*: `STDEV.S/P`, `VAR.S/P`, `PERCENTILE.INC/EXC`, `QUARTILE.INC/EXC`, `PERCENTRANK.INC/EXC`, `RANK.EQ/AVG`, `MODE.SNGL`, `GEOMEAN`, `HARMEAN`, `TRIMMEAN`, `SKEW`, `KURT`, `FREQUENCY`, `CORREL`, `SLOPE`, `INTERCEPT`, `RSQ`, `STEYX`, `COVARIANCE.P/S`, `FORECAST.LINEAR`, `LINEST`, `TREND`, `GROWTH`, `NORM.*`, `T.*`, `CHISQ.*`, `BINOM.DIST`, `POISSON.DIST`, `CONFIDENCE.NORM`, `MMULT`, `MDETERM`, `MINVERSE`.
  - *Math, Text, Info, Database & Engineering*: `MROUND`, `CEILING.MATH`, `FLOOR.MATH`, `GCD`, `LCM`, `COMBIN`/`PERMUT`, `ROMAN`/`ARABIC`, `BASE`/`DECIMAL`, `NUMBERVALUE`, `VALUETOTEXT`/`ARRAYTOTEXT`, `UNICODE`/`UNICHAR`, `ENCODEURL`, `CELL`/`TYPE`/`ERROR.TYPE`, `DSUM`/`DAVERAGE`/`DCOUNT`/`DGET`/`DMAX`/`DMIN`, `DEC2HEX`/`HEX2DEC`/`DEC2BIN`/`BIN2DEC`, `BIT*`, and `CONVERT`.
- **Tables, Analytics & Formatting**: Structured tables (`xl/tables/table*.xml` with automatic `SUBTOTAL` totals), interactive PivotTables & slicers, multi-value column filters, row/column outlines, freeze panes, formula auditing (`FormulaPrecedents`/`FormulaDependents` + trace arrows), live colored formula highlights, sparklines, data validation, defined names, full conditional formatting (`DataBar`, `ColorScale`, `IconSet`, `TopN`, `BottomN`, `AboveAverage`, `TextContains`, `DuplicateValues`, `Formula`), and charts (Bar, Line, Area, Pie, Scatter, Doughnut, Radar, Combo with secondary axis & OLS trendlines).
- **Views**: `SpreadsheetGridView`, `SpreadsheetFormulaBar`, `SpreadsheetTabBar`.

### PowerPoint (`.pptx`)

- **Design & Master Layouts**: Multi-layout Slide Master (`slideLayout*.xml`, `<p:txStyles>` placeholder inheritance) with visual Slide Master edit mode, angled linear gradients (`<a:lin>`), picture cropping (`SetElementCrop`), snapping auto-rerouting `<p:cxnSp>` connectors, editable SmartArt (5 auto-layouts), shapes, tables, and charts.
- **Slideshow & Media**: Real Morph transition interpolation (`Slide::InterpolateMorph`), stage animation timeline playback & motion paths, embedded video & cross-slide background audio (`HuxerUI::Media`), speaker notes, and Presenter View with zoomable notes & ink annotations.
- **Views**: `SlideStageView`, `SlideThumbnailListView`, `SlideNotesView`.

### Export, Printing & Streaming

| Capability | Public API |
| --- | --- |
| Vector PDF & Handouts | [`OfficeExporter::ToPdf()`](include/huxerui/office/export.h) — CJK/OTF HarfBuzz font subsetting, rich runs & variant headers/footers, bookmarks, links, multi-column pages, footnotes, tables, charts, sparklines, gradients, and handouts (`handout_slides_per_page`). |
| Slide Rasterization | `OfficeExporter::SlideToPng()` — offscreen PNG export of individual slides. |
| Text, Markdown, JSON, CSV | `OfficeExporter::ToMarkdown()`, `ToPlainText()`, `ToJson()`, `SheetToCsv()`, `StreamCsv()`. |
| AI / RAG Chunking | [`DocumentChunker`](include/huxerui/office/export.h) — `Chunk()` and `StreamChunks()` with source locators and estimated token counts. |
| Constant-Memory Streaming | [`OfficePackage`](include/huxerui/office/package.h) — `OpenWordReader()`, `OpenWorkbookReader()` (`StreamRows()`), `OpenPresentationReader()`. |
| System Printing | [`BuildPrintableDocument()`](include/huxerui/office/print.h) & `DefaultPrintOptions()` for `HuxerUI::Print`. |

---

## Library Integration

Requires the **HuxerUI SDK 0.8.0**, **CMake 3.20+**, and a **C / C++20** toolchain. Link `HuxerUI::Office`, include [`<huxerui/office.h>`](include/huxerui/office.h), and use `namespace huxerui::office`.

Add after `huxerui_add_app()` in your `CMakeLists.txt`:

```cmake
huxerui_use_library(my_app
    TARGET HuxerUI::Office
    URL "https://github.com/HuxerUI/Lib-Office.git"
    TAG "v0.3.0"
)
```

For a pinned revision, replace `TAG` with `COMMIT "<40-char-sha>"`. For a local sibling checkout:

```cmake
huxerui_use_library(my_app
    TARGET HuxerUI::Office
    PATH "${CMAKE_CURRENT_SOURCE_DIR}/../Lib-Office"
)
```

---

## Quick Start

### 1. Embed an Interactive Editor

Register `huxerui::office::Install` once in `AppOptions::application_hooks` for printing and media playback. `OfficeView` adapts automatically to Word, Excel, or PowerPoint documents.

```cpp
#include <huxerui/huxerui.h>
#include <huxerui/office.h>

using namespace huxerui;
using namespace huxerui::office;

View App() {
  auto session = UseOfficeController();
  if (!session.HasDocument()) {
    session.Load(OfficeDocument::CreateWord("Quarterly Report"));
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

### 2. Headless Workbook Creation

No window or application hook is required for file processing (`sheet_index` is 0-based; rows and columns are 1-based):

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

### 3. Open Asynchronously & Stream Large Workbooks

```cpp
Task<OfficeResult<void>> OpenInEditor(OfficeController session, FileReference file) {
  auto result = co_await OfficeDocument::OpenAsync(std::move(file));
  if (!result.Succeeded()) {
    co_return OfficeResult<void>::Failure(std::move(result).Error());
  }
  session.Load(std::move(result).Value());
  co_return OfficeResult<void>::Success();
}
```

```cpp
OfficeResult<double> SumColumnB(const huxerui::File& path) {
  auto pkg = OfficePackage::Open(path);
  if (!pkg.Succeeded()) return OfficeResult<double>::Failure(pkg.Error());
  auto reader = pkg->OpenWorkbookReader();
  if (!reader.Succeeded()) return OfficeResult<double>::Failure(reader.Error());

  double total = 0.0;
  auto st = reader->StreamRows(0, [&](const SheetRow& row) {
    if (row.row_index == 1) return true;
    for (const auto& cell : row.cells) {
      if (cell.col == 2 && cell.formula.empty() && cell.numeric_value) {
        total += *cell.numeric_value;
      }
    }
    return true;
  });
  return st.Succeeded() ? OfficeResult<double>::Success(total)
                        : OfficeResult<double>::Failure(st.Error());
}
```

---

## Session Model, Transactions & Events

- [`OfficeController`](include/huxerui/office/controller.h) owns the active document, undo/redo history, search state, and view state. Copies share a session; call `CreateSession()` for independent tabs.
- Pass a writable `FileReference` to `OfficeDocument::SaveAsync()` or `OfficeController::SaveAsync()` to save without a picker. Local files use atomic replacement. For references without a local path, the SDK copies a staged file through `ReplaceWithAsync()`. A provider failure can leave partial content, so retain your recovery draft until the save succeeds.
- Use `RunTransaction()` to group multiple mutations into a single atomic undo step with automatic rollback on `false` return or exception.
- Use `.Word()`, `.Spreadsheet()`, or `.Presentation()` for format-specific commands, and `Document()->AsWord()` / `AsWorkbook()` / `AsPresentation()` to inspect the underlying model.
- Mount handlers on views with `.On<OfficeEvents::DocumentChanged>(...)`, `CellEdited`, `CellSelected`, `SheetChanged`, `SlideChanged`, `OutlineSelected`, and `LinkActivated` (see [`view.h`](include/huxerui/office/view.h)).

---

## Compatibility & Limits

- **Supported Formats**: OOXML packages (`.docx`, `.xlsx`, `.pptx`, macro-enabled `.docm`/`.xlsm`/`.pptm`), CSV/TSV import, and Markdown-to-Word import. Legacy binary formats (`.doc`, `.xls`, `.ppt`) return `OfficeErrorCode::LegacyBinaryFormat`.
- **Encryption**: Password-protected ECMA-376 Agile Encrypted files are supported via `OpenOptions::password` and `WriteOptions::password`.
- **Safety Limits** (configurable in [`types.h`](include/huxerui/office/types.h)):

| Option | Default | Scope |
| --- | --- | --- |
| `OpenOptions::max_entries` | `200,000` | ZIP entries per package |
| `OpenOptions::max_part_bytes` | `128 MiB` | Single random-access XML part (`StreamRows()` bypasses this limit) |
| `ParseOptions::max_cells` | `1,000,000` | Cells per worksheet or across Word tables |
| `OpenOptions::wps_compatibility_mode` | `true` | Tolerates non-standard path separators and part-name casing |

---

## Dependencies

**HuxerUI Ecosystem** (pinned in [`CMakeLists.txt`](CMakeLists.txt)):
- [`HuxerUI::Archive`](https://github.com/HuxerUI/Lib-Archive) — indexed ZIP & streaming I/O
- [`HuxerUI::Charts`](https://github.com/HuxerUI/Lib-Charts) — offscreen & interactive chart painting
- [`HuxerUI::Markdown`](https://github.com/HuxerUI/Lib-Markdown) — inspector rendering & Markdown-to-Word AST import
- [`HuxerUI::Media`](https://github.com/HuxerUI/Lib-Media) — embedded audio/video playback
- [`HuxerUI::Print`](https://github.com/HuxerUI/Lib-Print) — cross-platform system print dialogs

**Private Permissive Dependencies** (zero GPL/AGPL, pinned in [`cmake/OfficeDependencies.cmake`](cmake/OfficeDependencies.cmake)):
- [pugixml 1.15](https://github.com/zeux/pugixml/tree/v1.15) (MIT) · [nlohmann/json 3.12.0](https://github.com/nlohmann/json/tree/v3.12.0) (MIT) · [mbedTLS 3.6.8 LTS](https://github.com/Mbed-TLS/mbedtls/releases/tag/mbedtls-3.6.8) (Apache-2.0) · [HarfBuzz 11.0.1](https://github.com/harfbuzz/harfbuzz/releases/tag/11.0.1) (MIT) · [MicroTeX](https://github.com/NanoMichael/MicroTeX) (MIT) + [tinyxml2 11.0.0](https://github.com/leethomason/tinyxml2) (Zlib) · [PCRE2 10.49](https://github.com/PCRE2Project/pcre2/releases/tag/pcre2-10.49) (BSD-3) · [rapidcsv 9.09](https://github.com/d99kris/rapidcsv) (BSD-3) · [dtl 1.21](https://github.com/cubicdaiya/dtl) (BSD-3) · [stb](https://github.com/nothings/stb) (MIT/Public Domain)

---

## Build & Test

Run from the repository root with the HuxerUI SDK and Ninja available (see [`.github/actions/setup-desktop/action.yml`](.github/actions/setup-desktop/action.yml) for CI toolchain details):

```sh
cmake -S . -B build -G Ninja -DCMAKE_BUILD_TYPE=Release -DBUILD_TESTING=ON
cmake --build build
ctest --test-dir build --output-on-failure
```

Use the [regression catalog](tests/scenarios/README.md) to find workflows by format, run a specific Catch2 scenario, and check platform behavior manually.

The Catch2 v3 suite ([`tests/`](tests)) verifies OOXML round-trip fidelity, the 334-function formula engine, compatibility corpora, adversarial fuzzing, scale benchmarks, concurrency, PDF/export, and headless UI interactions. Run the [desktop tests](.github/workflows/tests.yml) manually in GitHub Actions for Windows (Release and Debug), macOS (ARM64 and Intel), and Linux. The [release workflow](.github/workflows/release.yml) builds desktop and Android packages on manual dispatch, a `vMAJOR.MINOR.PATCH` tag push, or publication of a GitHub release. Only tag pushes and published releases upload release assets.

## License

[MIT](LICENSE).
