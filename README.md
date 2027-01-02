# Lib-Office

Native, zero-GPL C++20 office document engine and embeddable UI component kit for [HuxerUI](https://github.com/HuxerUI/HuxerUI) applications. Reads, edits, lays out, renders, prints, and exports **DOCX**, **XLSX**, and **PPTX** documents with no WebView or external office runtime.

C++20 headers · C++23 module `huxerui.office` · CMake target `HuxerUI::Office` · Header `<huxerui/office.h>` · Namespace `huxerui::office` · [MIT License](LICENSE)

[Installation](#installation) · [Quick Start](#quick-start) · [Views and Events](#views-and-events) · [Capabilities](#capabilities) · [Example Application](#example-application) · [Build & Test](#build--test)

---

## Showcase

Screenshots captured from [ClearOffice](examples/clear_office), the bundled multi-tab example application built on `HuxerUI::Office`. Editing cell **E4** from `212,000` to `324,000` recalculates the **F4** `SUM` total (`700,500` → `812,500`), growth rates, data bars, and sparklines live.

![Editing a quarterly forecast in Financials.xlsx and inspecting the recalculated SUM formula](docs/showcase/forecast.webp)

| DOCX · Document outline and table of contents | PPTX · Slide thumbnails, chart, and speaker notes |
| :---: | :---: |
| [![Spec.docx with its navigation pane open beside the first page](docs/showcase/document.png)](docs/showcase/document.png) | [![Roadmap.pptx showing a slide with a dual-axis chart and speaker notes](docs/showcase/presentation.png)](docs/showcase/presentation.png) |

---

## Installation

Requires **HuxerUI SDK 0.10.0**, **CMake 3.20+**, and a **C / C++20** toolchain. For a local checkout of Lib-Office 0.1.0, add `huxerui_use_library()` after `huxerui_add_app()` in your application's `CMakeLists.txt`:

```cmake
huxerui_use_library(my_app
    TARGET HuxerUI::Office
    PATH "${CMAKE_CURRENT_SOURCE_DIR}/../Lib-Office"
)
```

To pin a remote revision, set `LIB_OFFICE_COMMIT` to the full 40-character commit SHA and use:

```cmake
huxerui_use_library(my_app
    TARGET HuxerUI::Office
    URL "https://github.com/HuxerUI/Lib-Office.git"
    COMMIT "${LIB_OFFICE_COMMIT}"
)
```

If your application already declares `HuxerUI::Archive`, `HuxerUI::Print`, `HuxerUI::Charts`, `HuxerUI::Markdown`, or `HuxerUI::Media` before loading `Lib-Office`, `Lib-Office` reuses the existing targets automatically.

---

## Quick Start

### 1. Embed an Interactive Editor

Register `huxerui::office::Install` once in `AppOptions::application_hooks` to enable system printing and embedded media playback. `OfficeView` adapts automatically to Word, Excel, and PowerPoint documents.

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

### 2. Headless Document Creation

No window or `Install` hook is required for headless document processing (`sheet_index` is 0-based; worksheet rows and columns are 1-based):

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

### 3. Asynchronous Open and Constant-Memory Streaming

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

## Architecture & Session Model

- **`OfficeController`** ([`controller.h`](include/huxerui/office/controller.h)): Composition-retained handle (`UseOfficeController()`) owning the active `OfficeDocument`, undo/redo history, search state, theme mode, and view state. Copies share a session; call `CreateSession()` for independent multi-tab sessions.
- **Format Controllers & Models**: Use `.Word()`, `.Spreadsheet()`, and `.Presentation()` for undoable format commands, and `Document()->AsWord()` / `AsWorkbook()` / `AsPresentation()` to read the underlying document snapshot.
- **Transactions**: Call `RunTransaction()` to group multiple edits into one atomic undo step with automatic rollback on `false` return or exception.
- **Saving**: Pass a writable `FileReference` to `OfficeDocument::SaveAsync()` or `OfficeController::SaveAsync()`. Local files use atomic replacement; document-provider references without a local path stage a temporary file and commit via `ReplaceWithAsync()`. Unmodeled OOXML OPC parts (including `vbaProject.bin` macros and custom XML) are preserved on round-trip.

<details>
<summary>Public headers</summary>

| Header | Contents |
| --- | --- |
| [`<huxerui/office.h>`](include/huxerui/office.h) | Umbrella header including the full public API |
| [`<huxerui/office/types.h>`](include/huxerui/office/types.h) | Common enums, `OfficeResult<T>`, `OfficeError`, `OpenOptions`, `ParseOptions`, `WriteOptions` |
| [`<huxerui/office/document.h>`](include/huxerui/office/document.h) | `OfficeDocument` open/create/save/async I/O, CSV/TSV & Markdown import |
| [`<huxerui/office/package.h>`](include/huxerui/office/package.h) | `OfficePackage` low-memory streaming readers (`OpenWordReader`, `OpenWorkbookReader`, `OpenPresentationReader`) |
| [`<huxerui/office/model.h>`](include/huxerui/office/model.h) | Shared runs, paragraphs, tables, charts, media, and format models (`word/`, `spreadsheet/`, `presentation/`) |
| [`<huxerui/office/controller.h>`](include/huxerui/office/controller.h) | `OfficeController`, `UseOfficeController()`, undo/redo, search, transactions, and format controllers |
| [`<huxerui/office/view.h>`](include/huxerui/office/view.h) | `Install()`, composable Office views, view options, and `OfficeEvents` |
| [`<huxerui/office/export.h>`](include/huxerui/office/export.h) | `OfficeExporter` (PDF, PNG, Markdown, JSON, CSV) and `DocumentChunker` |
| [`<huxerui/office/print.h>`](include/huxerui/office/print.h) | `BuildPrintableDocument()` and `DefaultPrintOptions()` integration with `HuxerUI::Print` |

</details>

---

## Views and Events

All views adapt across HuxerUI `ViewportClass` breakpoints (`Expanded` desktop, `Medium` tablet, `Compact` mobile — overridable via `OfficeLayoutMode`) and support `Light`, `Dark`, and `EyeCare` theme modes.

| View | Scope | Description |
| --- | --- | --- |
| `OfficeView` | All | Primary workspace switching automatically across Word, Excel, PowerPoint, Backstage, and Print Preview |
| `OfficeRibbonView` | All | Context-aware tabbed Ribbon (`Home`, `Insert`, `Layout`, `Review`, `View`, and contextual tabs) with `OfficeRibbonCallbacks` |
| `OfficeSearchBar` | All | Live Find & Replace bar with case/whole-word/regex/wildcard/comments toggles and match navigation |
| `OfficeStatusBar` | All | Dirty state, page/word or selection metrics (`SUM`/`AVG`/`COUNT`), theme toggle, and zoom controls |
| `OfficeInspectorView` | All | Tabbed inspector for format properties, comments/revisions, Markdown, JSON, and token-estimated LLM chunks |
| `WordCanvasView` | Word | Rich A4 `PageLayout` / `WebFlow` canvas with rulers, inline/table editing, equations, shapes, and context menus |
| `WordOutlineView` | Word | Clickable document heading outline synchronized with `WordCanvasView` |
| `SpreadsheetGridView` | Excel | Virtualized worksheet grid with frozen panes, fill handle, merged cells, conditional formatting, filters, and floating charts |
| `SpreadsheetFormulaBar` | Excel | Active address box and `fx` editor with syntax-colored reference highlights, click-to-pick references, and autocomplete |
| `SpreadsheetTabBar` | Excel | Scrollable sheet tab bar with drag-reorder, color, rename, duplicate, delete, and add actions |
| `SlideStageView` | PowerPoint | Freeform slide canvas with marquee selection, rotation/snap handles, in-place text/table edit, Slide Sorter, and Slideshow/Presenter modes |
| `SlideThumbnailListView` | PowerPoint | Numbered slide navigator with drag-reorder, hide, layout, and background menus |
| `SlideNotesView` | PowerPoint | Editable speaker notes panel for the active slide |

**Events** (attach via `.On<OfficeEvents::...>(...)` on `OfficeView` or individual views):
- `OfficeEvents::DocumentChanged` — editing command, undo, or redo completed
- `OfficeEvents::CellSelected` / `CellEdited` / `SheetChanged` — spreadsheet navigation and commits
- `OfficeEvents::SlideChanged` — slide navigation in editor or slideshow
- `OfficeEvents::OutlineSelected` — heading selected in `WordOutlineView`
- `OfficeEvents::LinkActivated` — hyperlink activated (Ctrl/Cmd-click in editor, click in slideshow); host owns navigation

---

## Capabilities

### Word (`.docx`)

- **Layout & Typography**: Multi-page flow, 1–4 column sections, named styles, paragraph/run styling, tab stops, variant headers/footers (first/odd/even), page-bottom footnotes, flowing endnotes, and dual-page / fit-width / reflow modes.
- **Tables, Equations & Objects**: Merged cells, custom borders/shading, repeating header rows, nested tables, 2D OMML/LaTeX equations via MicroTeX, floating shapes with text wrapping, inline images, charts, and embedded video.
- **Enterprise Authoring**: Multi-level `<w:lvlText>` numbering, interactive `<w:sdt>` Content Controls (CheckBox, DropDown, DatePicker, PlainText), dynamic fields (`DATE`, `TITLE`, `AUTHOR`, `NUMWORDS`), TOC, captions, cross-references, Mail Merge (`MERGEFIELD` + CSV batch + combined PDF), comments, tracked changes, Myers diff comparison, and Markdown-to-Word import (`OfficeDocument::CreateWordFromMarkdown`).

### Excel (`.xlsx`)

- **334-Function Formula Engine**: DAG incremental recalculation, dynamic array spilling (`#SPILL!`, `A1#`), array constants & broadcasting, 3D cross-sheet references (`Q1:Q4!A1`), full structured table specifiers (`[#Headers]`, `[#Totals]`, `[#All]`, `[@Col]`), `_xlfn.`/`_xlpm.` compatibility, and PCRE2 regex functions.
- **Analytics & Formatting**: Structured tables (`xl/tables/table*.xml` with automatic `SUBTOTAL` totals), interactive PivotTables & slicers, multi-value column filters, row/column outlines, freeze panes, formula auditing (`FormulaPrecedents`/`FormulaDependents` + trace arrows), sparklines, data validation, defined names, conditional formatting (`DataBar`, `ColorScale`, `IconSet`, `TopN`, `BottomN`, `AboveAverage`, `TextContains`, `DuplicateValues`, `Formula`), and 8 chart types (Bar, Line, Area, Pie, Scatter, Doughnut, Radar, Combo with secondary axis & OLS trendlines).

<details>
<summary>Formula engine coverage (334 functions)</summary>

- **Excel 365, Lookup & Dynamic Arrays**: `XLOOKUP`, `XMATCH`, `FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `SEQUENCE`, `LET`, `LAMBDA`, `MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL`, `VSTACK`, `HSTACK`, `TAKE`, `DROP`, `EXPAND`, `WRAPROWS`, `WRAPCOLS`, `TOCOL`, `TOROW`, `GROUPBY`, `PIVOTBY`, `AGGREGATE`, `TEXTSPLIT`, `TEXTBEFORE`, `TEXTAFTER`, `REGEXMATCH`, `REGEXEXTRACT`, `REGEXREPLACE`, `FORMULATEXT`, `ADDRESS`, `SHEET`, `SHEETS`.
- **Financial & Date/Time**: `PMT`, `PV`, `FV` (5-arg), `RATE`, `NPER`, `IPMT`, `PPMT`, `CUMIPMT`, `CUMPRINC`, `NPV`, `XNPV`, `IRR`, `XIRR`, `MIRR`, `EFFECT`, `NOMINAL`, `SLN`, `DDB`, `SYD`, `DB`, `VDB`, `FVSCHEDULE`, `WORKDAY`, `WORKDAY.INTL`, `NETWORKDAYS`, `NETWORKDAYS.INTL`, `WEEKNUM`, `ISOWEEKNUM`, `YEARFRAC`, `DAYS360`, `DATEVALUE`, `TIMEVALUE`.
- **Statistics, Regression & Matrix**: `STDEV.S/P`, `VAR.S/P`, `PERCENTILE.INC/EXC`, `QUARTILE.INC/EXC`, `PERCENTRANK.INC/EXC`, `RANK.EQ/AVG`, `MODE.SNGL`, `GEOMEAN`, `HARMEAN`, `TRIMMEAN`, `SKEW`, `KURT`, `FREQUENCY`, `CORREL`, `SLOPE`, `INTERCEPT`, `RSQ`, `STEYX`, `COVARIANCE.P/S`, `FORECAST.LINEAR`, `LINEST`, `TREND`, `GROWTH`, `NORM.*`, `T.*`, `CHISQ.*`, `BINOM.DIST`, `POISSON.DIST`, `CONFIDENCE.NORM`, `MMULT`, `MDETERM`, `MINVERSE`.
- **Math, Text, Info, Database & Engineering**: `MROUND`, `CEILING.MATH`, `FLOOR.MATH`, `GCD`, `LCM`, `COMBIN`, `PERMUT`, `ROMAN`, `ARABIC`, `BASE`, `DECIMAL`, `NUMBERVALUE`, `VALUETOTEXT`, `ARRAYTOTEXT`, `UNICODE`, `UNICHAR`, `ENCODEURL`, `CELL`, `TYPE`, `ERROR.TYPE`, `DSUM`, `DAVERAGE`, `DCOUNT`, `DGET`, `DMAX`, `DMIN`, `DEC2HEX`, `HEX2DEC`, `DEC2BIN`, `BIN2DEC`, `BIT*`, `CONVERT`.

</details>

### PowerPoint (`.pptx`)

- **Master Layouts & Vector Graphics**: Multi-layout Slide Master (`slideLayout*.xml`, `<p:txStyles>` placeholder inheritance) with visual Slide Master editing, angled linear gradients (`<a:lin>`), picture cropping (`SetElementCrop`), snapping auto-rerouting `<p:cxnSp>` connectors, editable SmartArt (5 auto-layouts), shapes, tables, and charts.
- **Slideshow & Media**: Morph transition interpolation (`Slide::InterpolateMorph`), animation timeline playback & motion paths, embedded video & cross-slide background audio (`HuxerUI::Media`), speaker notes, laser/ink annotations, and Presenter View.

### Export, Printing & Streaming

| Capability | Public API |
| --- | --- |
| Vector PDF & Handouts | [`OfficeExporter::ToPdf()`](include/huxerui/office/export.h) — HarfBuzz OTF/TTF font subsetting, rich runs, variant headers/footers, bookmarks, links, multi-column pages, footnotes, tables, charts, sparklines, gradients, and handouts |
| Slide Rasterization | `OfficeExporter::SlideToPng()` — offscreen PNG export of individual slides |
| Text, Markdown, JSON, CSV | `OfficeExporter::ToMarkdown()`, `ToPlainText()`, `ToJson()`, `SheetToCsv()`, `StreamCsv()` |
| AI / RAG Chunking | [`DocumentChunker`](include/huxerui/office/export.h) — `Chunk()` and `StreamChunks()` with source locators and token estimates |
| Constant-Memory Streaming | [`OfficePackage`](include/huxerui/office/package.h) — `OpenWordReader()`, `OpenWorkbookReader()` (`StreamRows()`), `OpenPresentationReader()` |
| System Printing | [`BuildPrintableDocument()`](include/huxerui/office/print.h) and `DefaultPrintOptions()` for `HuxerUI::Print` |

---

## Compatibility, Encryption & Safety Limits

- **Supported Formats**: OOXML packages (`.docx`, `.xlsx`, `.pptx`, macro-preserving `.docm`/`.xlsm`/`.pptm`), CSV/TSV import, and Markdown-to-Word import. Legacy binary formats (`.doc`, `.xls`, `.ppt`) return `OfficeErrorCode::LegacyBinaryFormat`.
- **Encryption**: Password-protected ECMA-376 Agile AES-256 encrypted packages are supported via `OpenOptions::password` and `WriteOptions::password`.
- **Configurable Safety Limits** ([`types.h`](include/huxerui/office/types.h)):

| Option | Default | Scope |
| --- | --- | --- |
| `OpenOptions::max_entries` | `200,000` | ZIP entries per package |
| `OpenOptions::max_part_bytes` | `128 MiB` | Single random-access XML part (`StreamRows()` bypasses this limit) |
| `ParseOptions::max_cells` | `1,000,000` | Cells per worksheet or across Word tables |
| `OpenOptions::wps_compatibility_mode` | `true` | Tolerates non-standard path separators and part-name casing |

---

## Example Application

[`examples/clear_office`](examples/clear_office) ships **ClearOffice**, a multi-tab cross-platform office suite built directly on `HuxerUI::Office` demonstrating multi-document sessions, drag-and-drop, Light/Dark/EyeCare themes, encrypted file prompts, in-place save / Save As, per-tab auto-recovery drafts, native printing, and PDF export.

### Run from Source

Requires **HuxerUI SDK 0.10.0** (replace `windows` with `macos`, `linux`, or `android`):

```sh
cd examples/clear_office
huxerui run windows --build-system cmake --config release
```

### Prebuilt Downloads

After a release, installers and [`SHA256SUMS.txt`](https://github.com/HuxerUI/Lib-Office/releases/latest/download/SHA256SUMS.txt) are published on [GitHub Releases](https://github.com/HuxerUI/Lib-Office/releases):

| Platform | Package | Notes |
| --- | --- | --- |
| Windows x64 | [Installer (`.exe`)](https://github.com/HuxerUI/Lib-Office/releases/latest/download/ClearOffice-windows-x86_64.exe) | Unsigned installer |
| macOS Apple Silicon | [Disk Image (`.dmg`)](https://github.com/HuxerUI/Lib-Office/releases/latest/download/ClearOffice-macos-arm64.dmg) | Ad-hoc signed, not notarized |
| macOS Intel | [Disk Image (`.dmg`)](https://github.com/HuxerUI/Lib-Office/releases/latest/download/ClearOffice-macos-x86_64.dmg) | Ad-hoc signed, not notarized |
| Linux x64 | [AppImage](https://github.com/HuxerUI/Lib-Office/releases/latest/download/ClearOffice-linux-x86_64.AppImage) · [Debian (`.deb`)](https://github.com/HuxerUI/Lib-Office/releases/latest/download/ClearOffice-linux-x86_64.deb) | Requires GTK 4.14+ |
| Android arm64 | [APK (`.apk`)](https://github.com/HuxerUI/Lib-Office/releases/latest/download/ClearOffice-android-arm64-v8a.apk) | Debug-signed APK (`arm64-v8a`) |

---

## Dependencies

**HuxerUI Ecosystem** (pinned in [`CMakeLists.txt`](CMakeLists.txt) and [`mcpp.toml`](mcpp.toml)):
- [`HuxerUI::Archive`](https://github.com/HuxerUI/Lib-Archive) — indexed ZIP & streaming I/O
- [`HuxerUI::Charts`](https://github.com/HuxerUI/Lib-Charts) — offscreen & interactive chart painting
- [`HuxerUI::Markdown`](https://github.com/HuxerUI/Lib-Markdown) — inspector rendering & Markdown-to-Word AST import
- [`HuxerUI::Media`](https://github.com/HuxerUI/Lib-Media) — embedded audio/video playback
- [`HuxerUI::Print`](https://github.com/HuxerUI/Lib-Print) — cross-platform system print dialogs

**Private Permissive Dependencies** (zero GPL/AGPL, pinned in [`cmake/OfficeDependencies.cmake`](cmake/OfficeDependencies.cmake)):
[pugixml 1.16](https://github.com/zeux/pugixml/tree/v1.16) (MIT) ·
[nlohmann/json 3.12.0](https://github.com/nlohmann/json/tree/v3.12.0) (MIT) ·
[mbedTLS 3.6.8 LTS](https://github.com/Mbed-TLS/mbedtls/releases/tag/mbedtls-3.6.8) (Apache-2.0) ·
[HarfBuzz 11.0.1](https://github.com/harfbuzz/harfbuzz/releases/tag/11.0.1) (MIT) ·
[MicroTeX](https://github.com/NanoMichael/MicroTeX) (MIT) + [tinyxml2 11.0.0](https://github.com/leethomason/tinyxml2) (Zlib) ·
[PCRE2 10.49](https://github.com/PCRE2Project/pcre2/releases/tag/pcre2-10.49) (BSD-3) ·
[rapidcsv 9.09](https://github.com/d99kris/rapidcsv) (BSD-3) ·
[dtl 1.21](https://github.com/cubicdaiya/dtl) (BSD-3) ·
[stb](https://github.com/nothings/stb) (MIT / Public Domain)

---

## Build & Test

### CMake

Run from the repository root with the HuxerUI SDK and Ninja available (see [`.github/actions/setup-desktop/action.yml`](.github/actions/setup-desktop/action.yml) for CI toolchain setup):

```sh
cmake -S . -B build -G Ninja -DCMAKE_BUILD_TYPE=Release -DBUILD_TESTING=ON
cmake --build build
ctest --test-dir build --output-on-failure
```

The Catch2 v3 test suite ([`tests/`](tests)) verifies OOXML round-trip fidelity, the 334-function formula engine, compatibility corpora, adversarial fuzzing, scale benchmarks, concurrency, PDF/export, and windowless UI interactions. See the [regression catalog](tests/scenarios/README.md) to browse scenarios by format and run targeted test cases.

### mcpp

The C++23 module exports the same Office API as `<huxerui/office.h>`. The [ClearOffice manifest](examples/clear_office/mcpp.toml) shows how to use a local checkout. Both projects use the HuxerUI 0.10.0 Git revision because the registry still resolves some dependencies against an older SDK.

Use mcpp 2027.1.2.1 and the HuxerUI CLI. On Windows, mcpp uses Clang 23.1.6 with the Visual Studio C++ tools and Windows SDK. On Linux x64, it uses the system GTK, Poppler, CUPS and GStreamer development packages. See the [desktop setup](.github/actions/setup-desktop/action.yml) and [mcpp workflow](.github/workflows/mcpp.yml) for the package list.

```sh
mcpp build --release
mcpp test --profile release
cd examples/clear_office
huxerui run windows --build-system mcpp --config release
```

Replace `windows` with `linux` or `macos` on those desktops. The [module test](tests/module_import.cpp) imports `huxerui.office`, edits all three document formats, saves them to memory, and verifies the reopened content. The Catch2 suites run through CMake.

Both builds share the native dependency definitions in [OfficeDependencies.cmake](cmake/OfficeDependencies.cmake). The [mcpp adapter](cmake/CMakeLists.txt) installs the headers and static libraries for `build.mcpp`.

The [dependency patches](patches) cover Windows printing, Clang inlining in Media and the Linux Vorbis build. The [ClearOffice patch](examples/clear_office/patches/desktop-resources.patch) keeps Linux resources and the macOS bundle distinct from the executable in mcpp's build graph. All three patches apply to mcpp's private copies of the pinned sources.

### CI

- [Desktop Modules](.github/workflows/mcpp.yml) — manual Windows, macOS and Linux module tests and ClearOffice packaging without publishing.
- [Desktop Tests](.github/workflows/tests.yml) — Windows (Release & Debug), macOS (ARM64 & Intel), and Linux.
- [Release](.github/workflows/release.yml) — builds desktop and Android packages on manual dispatch, `vMAJOR.MINOR.PATCH` tag push, or GitHub release publication.

---

## License

[MIT](LICENSE).
