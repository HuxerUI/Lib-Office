#include <huxerui/app.h>
#include <huxerui/office/document.h>
#include <huxerui/office/export.h>
#include <huxerui/office/package.h>

#include "internal/cell_value.h"
#include "internal/comments.h"
#include "internal/document_save.h"
#include "internal/document_text.h"
#include "internal/number_format.h"
#include "internal/formula_engine.h"
#include "internal/temporary_file.h"
#include "internal/text_util.h"

#include <algorithm>
#include <cctype>
#include <cmath>
#include <cstdlib>
#include <ctime>
#include <filesystem>
#include <limits>
#include <sstream>

#include <rapidcsv.h>

namespace huxerui::office {

namespace strings = huxerui_office::strings;
using internal::DocumentText;

namespace {

std::string DefaultSheetName(std::size_t number) {
  return DocumentText(StringVariant::Format(strings::new_sheet_name, number), "Sheet" + std::to_string(number));
}

using internal::FormatCleanDouble;
using internal::ToLowerAscii;

using internal::Utf8CodepointCount;
using internal::Utf8CodepointSubstr;
std::filesystem::path Utf8ToFsPath(const std::string& utf8) {
  return std::filesystem::path(reinterpret_cast<const char8_t*>(utf8.c_str()));
}

} // namespace

std::string_view SlideLayoutName(SlideLayout layout) noexcept {
  switch (layout) {
    case SlideLayout::TitleSlide: return "Title Slide";
    case SlideLayout::TitleAndContent: return "Title & Content";
    case SlideLayout::TwoColumn: return "Two Column";
    case SlideLayout::SectionHeader: return "Section Header";
    case SlideLayout::PictureAndCaption: return "Picture & Caption";
    case SlideLayout::Blank: return "Blank";
  }
  return {};
}

std::string_view SlideTransitionName(SlideTransitionEffect transition) noexcept {
  switch (transition) {
    case SlideTransitionEffect::None: return "none";
    case SlideTransitionEffect::Fade: return "fade";
    case SlideTransitionEffect::Push: return "push";
    case SlideTransitionEffect::Wipe: return "wipe";
    case SlideTransitionEffect::Zoom: return "zoom";
    case SlideTransitionEffect::Morph: return "morph";
  }
  return {};
}

std::string CellAddress::ColumnToLetters(std::uint32_t col_1based) {
  if (col_1based == 0) return {};
  std::string out;
  std::uint32_t n = col_1based;
  while (n > 0) {
    --n;
    out.push_back(static_cast<char>('A' + (n % 26U)));
    n /= 26U;
  }
  std::reverse(out.begin(), out.end());
  return out;
}

std::string CellAddress::Format(std::uint32_t row_1based, std::uint32_t col_1based) {
  return ColumnToLetters(col_1based) + std::to_string(row_1based);
}

std::optional<CellPosition> CellAddress::Parse(std::string_view ref) {
  std::uint32_t col = 0;
  std::uint32_t row = 0;
  std::size_t i = 0;
  while (i < ref.size() && ref[i] == '$') ++i;
  const std::size_t col_start = i;
  while (i < ref.size() && ((ref[i] >= 'A' && ref[i] <= 'Z') || (ref[i] >= 'a' && ref[i] <= 'z'))) {
    const char c = (ref[i] >= 'a') ? static_cast<char>(ref[i] - 'a' + 'A') : ref[i];
    if (col > 1000000U) return std::nullopt;
    col = col * 26U + static_cast<std::uint32_t>(c - 'A' + 1);
    ++i;
  }
  if (i == col_start) return std::nullopt;
  while (i < ref.size() && ref[i] == '$') ++i;
  const std::size_t row_start = i;
  while (i < ref.size() && ref[i] >= '0' && ref[i] <= '9') {
    if (row > 100000000U) return std::nullopt;
    row = row * 10U + static_cast<std::uint32_t>(ref[i] - '0');
    ++i;
  }
  if (i == row_start || i != ref.size() || row == 0 || col == 0) return std::nullopt;
  return CellPosition{row, col};
}

std::optional<CellRange> CellAddress::ParseRange(std::string_view ref) {
  const auto parse = [](std::string_view part) {
    while (!part.empty() && (part.front() == ' ' || part.front() == '\t')) part.remove_prefix(1);
    while (!part.empty() && (part.back() == ' ' || part.back() == '\t')) part.remove_suffix(1);
    return Parse(part);
  };
  const auto colon = ref.find(':');
  const auto start = parse(ref.substr(0, colon));
  if (!start) return std::nullopt;
  const auto end = colon == std::string_view::npos ? start : parse(ref.substr(colon + 1));
  if (!end) return std::nullopt;
  return CellRange{*start, *end};
}

std::string OfficeParagraph::PlainText(bool include_deletions) const {
  std::string out;
  for (const auto& r : runs) {
    if (r.is_deletion && !include_deletions) continue;
    out.append(r.text);
  }
  for (const auto& m : math_expressions) {
    if (!out.empty() && out.back() != ' ') out.push_back(' ');
    out.append(m);
  }
  return out;
}

bool OfficeParagraph::IsEmpty() const noexcept {
  if (!image_ids.empty() || !math_expressions.empty()) return false;
  for (const auto& r : runs) {
    if (r.page_field || !r.text.empty()) return false;
  }
  return true;
}

std::string OfficeTableCell::PlainText(bool include_deletions) const {
  std::string out;
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    if (i > 0) out.push_back('\n');
    out.append(paragraphs[i].PlainText(include_deletions));
  }
  for (const auto& nested : nested_tables) {
    for (const auto& row : nested.rows) {
      std::string line;
      for (std::size_t c = 0; c < row.cells.size(); ++c) {
        if (row.cells[c].is_merged_continuation) continue;
        if (!line.empty()) line.append(" | ");
        line.append(row.cells[c].PlainText(include_deletions));
      }
      if (!line.empty()) {
        if (!out.empty()) out.push_back('\n');
        out.append(line);
      }
    }
  }
  return out;
}

bool OfficeTableCell::operator==(const OfficeTableCell&) const = default;

std::size_t OfficeTable::ColCount() const noexcept {
  std::size_t cols = 0;
  for (const auto& row : rows) {
    std::size_t c = 0;
    for (std::size_t i = 0; i < row.cells.size(); ++i) {
      const auto span = std::max<std::uint32_t>(1, row.cells[i].col_span);
      c += span;
      for (std::uint32_t n = 1; n < span && i + 1 < row.cells.size() && row.cells[i + 1].is_merged_continuation; ++n) ++i;
    }
    cols = std::max(cols, c);
  }
  return cols;
}

TableBorderSides OfficeTable::EffectiveBorders() const noexcept {
  if (!show_borders) return TableBorderSides{false, false, false, false, false, false};
  switch (border_preset) {
    case TableBorderPreset::All: return TableBorderSides{};
    case TableBorderPreset::OuterBox: return TableBorderSides{true, true, true, true, false, false};
    case TableBorderPreset::ThreeLine: return TableBorderSides{true, true, false, false, true, false};
    case TableBorderPreset::None: return TableBorderSides{false, false, false, false, false, false};
    case TableBorderPreset::Custom: return custom_borders;
  }
  return TableBorderSides{};
}

std::string Footnote::PlainText() const {
  std::string out;
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    if (i > 0) out.push_back('\n');
    out.append(paragraphs[i].PlainText());
  }
  return out;
}

std::string HeaderFooter::PlainText() const {
  std::string out;
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    if (i > 0) out.push_back('\n');
    out.append(paragraphs[i].PlainText());
  }
  return out;
}

std::vector<OutlineItem> WordDocument::BuildOutline() const {
  std::vector<OutlineItem> out;
  for (std::size_t i = 0; i < blocks.size(); ++i) {
    if (blocks[i].kind == BlockKind::Paragraph && blocks[i].paragraph.heading_level > 0) {
      out.push_back(OutlineItem{i, blocks[i].paragraph.heading_level, blocks[i].paragraph.PlainText()});
    }
  }
  return out;
}

std::string OfficeCell::FormulaBarText() const {
  if (!formula.empty()) return "=" + formula;
  return std::string(DisplayText());
}

std::string CellSelection::Address() const {
  if (anchor_row == end_row && anchor_col == end_col) {
    return CellAddress::Format(anchor_row, anchor_col);
  }
  return CellAddress::Format(std::min(anchor_row, end_row), std::min(anchor_col, end_col)) + ":" +
         CellAddress::Format(std::max(anchor_row, end_row), std::max(anchor_col, end_col));
}

const OfficeCell* Worksheet::CellAt(std::uint32_t row, std::uint32_t col) const noexcept {
  auto rit = std::lower_bound(rows.begin(), rows.end(), row,
                              [](const SheetRow& r, std::uint32_t idx) { return r.row_index < idx; });
  if (rit == rows.end() || rit->row_index != row) return nullptr;
  auto cit = std::lower_bound(rit->cells.begin(), rit->cells.end(), col,
                              [](const OfficeCell& c, std::uint32_t idx) { return c.col < idx; });
  if (cit != rit->cells.end() && cit->col == col) return &(*cit);
  return nullptr;
}

OfficeCell* Worksheet::MutableCellAt(std::uint32_t row, std::uint32_t col) noexcept {
  auto rit = std::lower_bound(rows.begin(), rows.end(), row,
                              [](const SheetRow& r, std::uint32_t idx) { return r.row_index < idx; });
  if (rit == rows.end() || rit->row_index != row) return nullptr;
  auto cit = std::lower_bound(rit->cells.begin(), rit->cells.end(), col,
                              [](const OfficeCell& c, std::uint32_t idx) { return c.col < idx; });
  if (cit != rit->cells.end() && cit->col == col) return &(*cit);
  return nullptr;
}

const OfficeCell* Worksheet::CellByRef(std::string_view a1_ref) const noexcept {
  if (auto rc = CellAddress::Parse(a1_ref)) return CellAt(rc->row, rc->col);
  return nullptr;
}

OfficeCell* internal::EnsureSheetCell(Worksheet& sheet, std::uint32_t row, std::uint32_t col) {
  if (row == 0 || col == 0) return nullptr;
  auto& rows = sheet.rows;
  auto row_it = std::lower_bound(rows.begin(), rows.end(), row,
                                 [](const SheetRow& r, std::uint32_t idx) { return r.row_index < idx; });
  if (row_it == rows.end() || row_it->row_index != row) {
    row_it = rows.insert(row_it, SheetRow{.row_index = row});
  }
  auto& cells = row_it->cells;
  auto cell_it = std::lower_bound(cells.begin(), cells.end(), col,
                                  [](const OfficeCell& c, std::uint32_t ci) { return c.col < ci; });
  if (cell_it == cells.end() || cell_it->col != col) {
    cell_it = cells.insert(cell_it, OfficeCell{.row = row, .col = col, .ref = CellAddress::Format(row, col)});
  }
  sheet.max_row = std::max(sheet.max_row, row);
  sheet.max_col = std::max(sheet.max_col, col);
  return &*cell_it;
}

void internal::ClearCellValue(OfficeCell& cell) {
  cell.type = CellValueType::Empty;
  cell.raw_value.clear();
  cell.formatted_value.clear();
  cell.formula.clear();
  cell.numeric_value.reset();
  cell.bool_value.reset();
  cell.has_cached_value = false;
  cell.is_spilled = false;
  cell.rich_runs.clear();
}

void internal::SetCellString(OfficeCell& cell, std::string text, std::vector<OfficeRun> runs) {
  ClearCellValue(cell);
  if (text.empty()) return;
  cell.type = CellValueType::String;
  cell.raw_value = std::move(text);
  cell.formatted_value = cell.raw_value;
  cell.rich_runs = std::move(runs);
}

bool internal::HasCellRichText(const OfficeCell& cell) {
  if (cell.rich_runs.empty() || cell.type != CellValueType::String || !cell.formula.empty() ||
      cell.raw_value.empty() || cell.DisplayText() != cell.raw_value) return false;
  std::string_view remaining = cell.raw_value;
  for (const auto& run : cell.rich_runs) {
    if (!remaining.starts_with(run.text)) return false;
    remaining.remove_prefix(run.text.size());
  }
  return remaining.empty();
}

bool Worksheet::SetCellInput(std::uint32_t row, std::uint32_t col, std::string_view input) {
  if (row == 0 || col == 0) return false;
  if (input.empty()) {
    auto row_it = std::lower_bound(rows.begin(), rows.end(), row,
                                   [](const SheetRow& r, std::uint32_t idx) { return r.row_index < idx; });
    if (row_it != rows.end() && row_it->row_index == row) {
      auto& cells = row_it->cells;
      auto cell = std::find_if(cells.begin(), cells.end(), [col](const OfficeCell& c) { return c.col == col; });
      if (cell != cells.end()) {
        internal::ClearCellValue(*cell);
        // Drop only an unformatted placeholder. Cell metadata and row geometry survive Delete.
        if (*cell == OfficeCell{.row = row, .col = col, .ref = cell->ref}) cells.erase(cell);
      }
      if (*row_it == SheetRow{.row_index = row}) rows.erase(row_it);
    }
  } else {
    OfficeCell& cell = *internal::EnsureSheetCell(*this, row, col);
    if (input.front() == '=') {
      std::string expression(input);
      internal::ClearCellValue(cell);
      cell.formula = expression.substr(1);
      internal::EvaluateFormulaToCell(*this, cell, expression);
      cell.has_cached_value = true;
    } else {
      internal::UpdateCellLiteral(cell, input);
    }
  }
  RecalculateFormulas();
  return true;
}

void Worksheet::InsertRow(std::uint32_t row_index) {
  if (row_index == 0) row_index = 1;
  internal::ShiftSheetComments(*this, &CellPosition::row, row_index, 1);
  for (auto& r : rows) {
    if (r.row_index >= row_index) {
      r.row_index += 1;
      for (auto& c : r.cells) {
        c.row = r.row_index;
        c.ref = CellAddress::Format(c.row, c.col);
      }
    }
  }
  max_row += 1;
}

const Worksheet* Workbook::FindSheet(std::string_view name) const noexcept {
  for (const auto& s : sheets) if (s.name == name) return &s;
  return nullptr;
}

Worksheet* Workbook::FindSheetMutable(std::string_view name) noexcept {
  for (auto& s : sheets) if (s.name == name) return &s;
  return nullptr;
}


std::string SlideElement::PlainText() const {
  std::string out;
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    if (i > 0) out.push_back('\n');
    out.append(paragraphs[i].PlainText());
  }
  if (table.has_value()) {
    for (const auto& r : table->rows) {
      if (!out.empty()) out.push_back('\n');
      for (std::size_t c = 0; c < r.cells.size(); ++c) {
        if (c > 0) out.push_back('\t');
        out.append(r.cells[c].PlainText());
      }
    }
  }
  for (const auto& ch : children) {
    const std::string sub = ch.PlainText();
    if (!sub.empty()) {
      if (!out.empty()) out.push_back('\n');
      out.append(sub);
    }
  }
  return out;
}

void SlideElement::RebuildSmartArtChildren() {
  if (!smart_art.has_value()) return;
  children.clear();
  const auto& nodes = smart_art->nodes;
  if (nodes.empty()) return;

  const double ew = (width_pt > 10.0) ? width_pt : 680.0;
  const double eh = (height_pt > 10.0) ? height_pt : 220.0;
  child_x_pt = 0.0;
  child_y_pt = 0.0;
  child_width_pt = ew;
  child_height_pt = eh;

  static constexpr const char* kPalette[6] = {"2B579A", "217346", "D24726", "7C3AED", "0284C7", "D97706"};
  const std::size_t n = nodes.size();
  auto make_node = [&](std::size_t idx, SlideShapeKind sk, double x, double y, double w, double h) {
    SlideElement el;
    el.kind = SlideElementKind::Shape;
    el.shape_kind = sk;
    el.name = "SmartArtNode" + std::to_string(idx + 1);
    el.x_pt = x;
    el.y_pt = y;
    el.width_pt = std::max(24.0, w);
    el.height_pt = std::max(20.0, h);
    el.fill_rgb = nodes[idx].fill_rgb.empty() ? std::string(kPalette[idx % 6]) : nodes[idx].fill_rgb;
    el.text_rgb = "FFFFFF";
    el.align = ParagraphAlign::Center;
    el.font_size_pt = std::clamp(std::min(el.height_pt * 0.28, 15.0), 10.0, 15.0);
    el.paragraphs.push_back(OfficeParagraph{
        .runs = {OfficeRun{.text = nodes[idx].text, .bold = true, .color_rgb = "FFFFFF"}},
        .align = ParagraphAlign::Center,
    });
    return el;
  };
  auto make_conn = [&](std::size_t idx, SlideShapeKind sk, double x, double y, double w, double h) {
    SlideElement el;
    el.kind = SlideElementKind::Shape;
    el.shape_kind = sk;
    el.name = "SmartArtConn" + std::to_string(idx + 1);
    el.x_pt = x;
    el.y_pt = y;
    el.width_pt = std::max(6.0, w);
    el.height_pt = std::max(6.0, h);
    el.fill_rgb = "94A3B8";
    el.stroke_rgb = "94A3B8";
    return el;
  };

  if (smart_art->layout == SmartArtLayout::List) {
    const double gap = 10.0;
    const double rh = std::max(24.0, (eh - gap * static_cast<double>(n - 1)) / static_cast<double>(n));
    for (std::size_t i = 0; i < n; ++i) {
      children.push_back(make_node(i, SlideShapeKind::RoundedRect, 0.0, static_cast<double>(i) * (rh + gap), ew, rh));
    }
    return;
  }

  if (smart_art->layout == SmartArtLayout::Pyramid) {
    const double gap = 6.0;
    const double rh = std::max(24.0, (eh - gap * static_cast<double>(n - 1)) / static_cast<double>(n));
    for (std::size_t i = 0; i < n; ++i) {
      const double frac = 0.34 + 0.66 * (static_cast<double>(i + 1) / static_cast<double>(n));
      const double w = ew * frac;
      children.push_back(make_node(i, SlideShapeKind::RoundedRect, (ew - w) * 0.5, static_cast<double>(i) * (rh + gap), w, rh));
    }
    return;
  }

  if (smart_art->layout == SmartArtLayout::Hierarchy) {
    if (n == 1) {
      children.push_back(make_node(0, SlideShapeKind::RoundedRect, ew * 0.25, eh * 0.25, ew * 0.5, eh * 0.5));
      return;
    }
    const double top_w = std::min(ew * 0.44, 240.0);
    const double top_h = std::max(36.0, eh * 0.34);
    const double top_x = (ew - top_w) * 0.5;
    const double bot_y = top_h + std::max(28.0, eh * 0.26);
    const double bot_h = std::max(36.0, eh - bot_y);
    const std::size_t child_cnt = n - 1;
    const double gap = 12.0;
    const double cw = std::max(44.0, (ew - gap * static_cast<double>(child_cnt - 1)) / static_cast<double>(child_cnt));
    const double mid_y = top_h + (bot_y - top_h) * 0.5;
    // Vertical trunk + horizontal bar connecting root to children
    children.push_back(make_conn(0, SlideShapeKind::Rectangle, ew * 0.5 - 1.5, top_h, 3.0, mid_y - top_h));
    if (child_cnt > 1) {
      const double first_cx = cw * 0.5;
      const double last_cx = static_cast<double>(child_cnt - 1) * (cw + gap) + cw * 0.5;
      children.push_back(make_conn(1, SlideShapeKind::Rectangle, first_cx, mid_y - 1.5, last_cx - first_cx, 3.0));
    }
    for (std::size_t ci = 0; ci < child_cnt; ++ci) {
      const double cx = static_cast<double>(ci) * (cw + gap) + cw * 0.5;
      children.push_back(make_conn(ci + 2, SlideShapeKind::Rectangle, cx - 1.5, mid_y, 3.0, bot_y - mid_y));
    }
    children.push_back(make_node(0, SlideShapeKind::RoundedRect, top_x, 0.0, top_w, top_h));
    for (std::size_t ci = 0; ci < child_cnt; ++ci) {
      children.push_back(make_node(ci + 1, SlideShapeKind::RoundedRect, static_cast<double>(ci) * (cw + gap), bot_y, cw, bot_h));
    }
    return;
  }

  if (smart_art->layout == SmartArtLayout::Cycle) {
    const double cx = ew * 0.5;
    const double cy = eh * 0.5;
    const double nw = std::clamp(ew / (static_cast<double>(n) * 0.85 + 1.2), 72.0, 148.0);
    const double nh = std::clamp(eh * 0.28, 36.0, 66.0);
    const double rx = std::max(24.0, ew * 0.5 - nw * 0.56);
    const double ry = std::max(18.0, eh * 0.5 - nh * 0.56);
    constexpr double kPi = 3.14159265358979323846;
    for (std::size_t i = 0; i < n; ++i) {
      const double ang = -kPi * 0.5 + (2.0 * kPi * static_cast<double>(i)) / static_cast<double>(n);
      const double nx = cx + std::cos(ang) * rx - nw * 0.5;
      const double ny = cy + std::sin(ang) * ry - nh * 0.5;
      children.push_back(make_node(i, SlideShapeKind::Ellipse, nx, ny, nw, nh));
    }
    return;
  }

  // Default: Process (horizontal rounded cards with ArrowRight connectors between steps)
  const double arrow_w = (n > 1) ? std::clamp(ew * 0.035, 14.0, 26.0) : 0.0;
  const double gap = (n > 1) ? 8.0 : 0.0;
  const double total_conns = (n > 1) ? static_cast<double>(n - 1) * (arrow_w + gap * 2.0) : 0.0;
  const double nw = std::max(44.0, (ew - total_conns) / static_cast<double>(n));
  const double nh = eh * 0.68;
  const double ny = (eh - nh) * 0.5;
  double cursor = 0.0;
  for (std::size_t i = 0; i < n; ++i) {
    children.push_back(make_node(i, SlideShapeKind::RoundedRect, cursor, ny, nw, nh));
    cursor += nw;
    if (i + 1 < n) {
      cursor += gap;
      children.push_back(make_conn(i, SlideShapeKind::ArrowRight, cursor, eh * 0.5 - 10.0, arrow_w, 20.0));
      cursor += arrow_w + gap;
    }
  }
}

std::string Slide::NotesText() const {
  std::string out;
  for (std::size_t i = 0; i < notes.size(); ++i) {
    if (i > 0) out.push_back('\n');
    out.append(notes[i].PlainText());
  }
  return out;
}

OfficeResult<OfficeDocument> OfficeDocument::Open(const File& file, ParseOptions options) {
  auto pkg = OfficePackage::Open(file, options.open);
  if (!pkg.Succeeded()) return OfficeResult<OfficeDocument>::Failure(std::move(pkg.Error()));
  return pkg->ReadDocument(options);
}

OfficeResult<OfficeDocument> OfficeDocument::Open(std::span<const std::byte> bytes, ParseOptions options) {
  auto pkg = OfficePackage::Open(bytes, options.open);
  if (!pkg.Succeeded()) return OfficeResult<OfficeDocument>::Failure(std::move(pkg.Error()));
  return pkg->ReadDocument(options);
}

Task<OfficeResult<OfficeDocument>> OfficeDocument::OpenAsync(File file,
                                                             ParseOptions options) {
  co_return co_await RunWorker([f = std::move(file), opts = std::move(options)]() {
    return OfficeDocument::Open(f, opts);
  });
}

Task<OfficeResult<OfficeDocument>> OfficeDocument::OpenAsync(FileReference file,
                                                             ParseOptions options) {
  auto pkg = co_await OfficePackage::OpenAsync(std::move(file), options.open);
  if (!pkg.Succeeded()) co_return OfficeResult<OfficeDocument>::Failure(std::move(pkg.Error()));
  co_return co_await pkg->ReadDocumentAsync(std::move(options));
}

namespace {

char DetectCsvDelimiter(std::string_view text) {
  bool in_quotes = false;
  std::size_t commas = 0, tabs = 0, semis = 0;
  for (std::size_t i = 0; i < text.size(); ++i) {
    const char ch = text[i];
    if (ch == '"') {
      if (in_quotes && i + 1 < text.size() && text[i + 1] == '"') {
        ++i;
      } else {
        in_quotes = !in_quotes;
      }
      continue;
    }
    if (!in_quotes) {
      if (ch == '\n' || ch == '\r') {
        if (commas > 0 || tabs > 0 || semis > 0) break;
        continue;
      }
      if (ch == ',') ++commas;
      else if (ch == '\t') ++tabs;
      else if (ch == ';') ++semis;
    }
  }
  if (tabs > commas && tabs >= semis) return '\t';
  if (semis > commas && semis > tabs) return ';';
  return ',';
}

std::string NormalizeCsvText(std::string_view raw) {
  if (raw.size() >= 3 && static_cast<unsigned char>(raw[0]) == 0xEF &&
      static_cast<unsigned char>(raw[1]) == 0xBB && static_cast<unsigned char>(raw[2]) == 0xBF) {
    raw.remove_prefix(3);
  }
  std::string out;
  out.reserve(raw.size());
  for (std::size_t i = 0; i < raw.size(); ++i) {
    if (raw[i] == '\r') {
      if (i + 1 < raw.size() && raw[i + 1] == '\n') continue;
      out.push_back('\n');
    } else {
      out.push_back(raw[i]);
    }
  }
  return out;
}

} // namespace

OfficeResult<OfficeDocument> OfficeDocument::OpenCsv(std::string_view csv_text, CsvImportOptions options) {
  const std::string normalized = NormalizeCsvText(csv_text);
  const char delim = (options.delimiter != '\0') ? options.delimiter : DetectCsvDelimiter(normalized);

  OfficeDocument doc = OfficeDocument::CreateWorkbook(
      options.sheet_name.empty() ? std::string("CSV Import") : options.sheet_name);
  auto& wb = *doc.AsWorkbook();
  auto& ws = wb.sheets[0];
  if (!options.sheet_name.empty()) ws.name = options.sheet_name;

  if (normalized.empty()) {
    return OfficeResult<OfficeDocument>::Success(std::move(doc));
  }

  try {
    std::istringstream iss(normalized);
    const rapidcsv::Document rdoc(
        iss,
        rapidcsv::LabelParams(-1, -1),
        rapidcsv::SeparatorParams(delim, options.trim_whitespace, false, true, true));

    const std::size_t row_count = rdoc.GetRowCount();
    ws.rows.reserve(row_count);
    bool has_formulas = false;
    for (std::size_t ri = 0; ri < row_count; ++ri) {
      const std::vector<std::string> fields = rdoc.GetRow<std::string>(ri);
      const std::uint32_t row_idx = static_cast<std::uint32_t>(ri + 1);
      SheetRow sr;
      sr.row_index = row_idx;
      sr.cells.reserve(fields.size());
      for (std::size_t ci = 0; ci < fields.size(); ++ci) {
        const std::string& val = fields[ci];
        if (val.empty()) continue;
        const std::uint32_t col_idx = static_cast<std::uint32_t>(ci + 1);
        OfficeCell cell;
        cell.row = row_idx;
        cell.col = col_idx;
        cell.ref = CellAddress::Format(row_idx, col_idx);
        if (options.interpret_formulas && val.front() == '=' && val.size() > 1) {
          has_formulas = true;
          cell.type = CellValueType::Formula;
          cell.formula = val.substr(1);
          cell.raw_value = val;
          cell.formatted_value = val;
        } else {
          const std::string lo = ToLowerAscii(val);
          if (lo == "true" || lo == "false") {
            cell.type = CellValueType::Boolean;
            cell.bool_value = (lo == "true");
            cell.raw_value = *cell.bool_value ? "TRUE" : "FALSE";
            cell.formatted_value = cell.raw_value;
          } else {
            char* endp = nullptr;
            const double dv = std::strtod(val.c_str(), &endp);
            if (endp != val.c_str() && endp && *endp == '\0' && std::isfinite(dv)) {
              cell.type = CellValueType::Number;
              cell.numeric_value = dv;
              cell.raw_value = val;
              cell.formatted_value = val;
            } else {
              cell.type = CellValueType::String;
              cell.raw_value = val;
              cell.formatted_value = val;
            }
          }
        }
        ws.max_row = std::max(ws.max_row, row_idx);
        ws.max_col = std::max(ws.max_col, col_idx);
        sr.cells.push_back(std::move(cell));
      }
      if (!sr.cells.empty()) ws.rows.push_back(std::move(sr));
    }
    if (has_formulas) ws.RecalculateFormulas(&wb);
  } catch (const std::exception& ex) {
    return OfficeResult<OfficeDocument>::Failure(
        {OfficeErrorCode::InvalidArchive, std::string("Failed to parse CSV: ") + ex.what(), {}, std::nullopt});
  }

  return OfficeResult<OfficeDocument>::Success(std::move(doc));
}

OfficeResult<OfficeDocument> OfficeDocument::OpenCsv(const File& file, CsvImportOptions options) {
  auto raw = file.ReadBytes();
  if (!raw.Succeeded()) {
    OfficeErrorCode code = OfficeErrorCode::IoError;
    if (raw.Error().code == IoErrorCode::NotFound) code = OfficeErrorCode::FileNotFound;
    else if (raw.Error().code == IoErrorCode::TooLarge) code = OfficeErrorCode::LimitExceeded;
    return OfficeResult<OfficeDocument>::Failure({code, raw.Error().message, {}, raw.Error()});
  }
  const std::string_view sv(reinterpret_cast<const char*>(raw->data()), raw->size());
  if (options.sheet_name.empty()) {
    const std::filesystem::path p = Utf8ToFsPath(file.Path());
    const auto stem = p.stem().u8string();
    if (!stem.empty()) options.sheet_name.assign(reinterpret_cast<const char*>(stem.data()), stem.size());
  }
  return OpenCsv(sv, std::move(options));
}

Task<OfficeResult<OfficeDocument>> OfficeDocument::OpenCsvAsync(FileReference file,
                                                                CsvImportOptions options) {
  if (options.sheet_name.empty()) {
    std::string name = file.Name();
    if (const std::size_t dot = name.find_last_of('.'); dot != std::string::npos) name = name.substr(0, dot);
    if (!name.empty()) options.sheet_name = std::move(name);
  }
  auto bytes = co_await file.ReadBytesAsync();
  if (!bytes.Succeeded()) {
    OfficeErrorCode code = OfficeErrorCode::IoError;
    if (bytes.Error().code == IoErrorCode::NotFound) code = OfficeErrorCode::FileNotFound;
    else if (bytes.Error().code == IoErrorCode::TooLarge) code = OfficeErrorCode::LimitExceeded;
    co_return OfficeResult<OfficeDocument>::Failure({code, bytes.Error().message, {}, bytes.Error()});
  }
  co_return co_await RunWorker([b = std::move(bytes.Value()), opts = std::move(options)]() mutable {
    const std::string_view sv(reinterpret_cast<const char*>(b.data()), b.size());
    return OfficeDocument::OpenCsv(sv, std::move(opts));
  });
}

OfficeDocument OfficeDocument::CreateWord(std::string title) {
  OfficeDocument doc;
  doc.producer_.producer = DocumentProducer::LibOffice;
  doc.metadata_.title = std::move(title);
  auto& w = doc.content_.emplace<WordDocument>();
  w.sections.push_back(PageSetup{});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{.runs = {OfficeRun{.text = doc.metadata_.title, .bold = true}},
                                   .heading_level = 1}});
  return doc;
}

OfficeDocument OfficeDocument::CreateWorkbook(std::string title) {
  OfficeDocument doc;
  doc.producer_.producer = DocumentProducer::LibOffice;
  doc.metadata_.title = std::move(title);
  auto& wb = doc.content_.emplace<Workbook>();
  wb.sheets.push_back(Worksheet{.name = DefaultSheetName(1), .sheet_id = "1"});
  return doc;
}

OfficeDocument OfficeDocument::CreatePresentation(std::string title) {
  OfficeDocument doc;
  doc.producer_.producer = DocumentProducer::LibOffice;
  doc.metadata_.title = std::move(title);
  auto& p = doc.content_.emplace<Presentation>();
  p.slides.push_back(Slide{.index = 1, .slide_id = "256", .title = doc.metadata_.title});
  return doc;
}

DocumentFormat OfficeDocument::Format() const noexcept {
  if (AsWord()) return DocumentFormat::Docx;
  if (AsWorkbook()) return DocumentFormat::Xlsx;
  if (AsPresentation()) return DocumentFormat::Pptx;
  return DocumentFormat::Unknown;
}

const MediaAsset* OfficeDocument::FindMedia(std::string_view id) const noexcept {
  for (const auto& m : media_) if (m.id == id) return &m;
  return nullptr;
}

std::vector<SearchMatch> OfficeDocument::Search(std::string_view query, SearchOptions options) const {
  std::vector<SearchMatch> matches;
  if (query.empty() || options.max_matches == 0) return matches;

  auto add_comment = [&](SearchMatch match, const std::string& text, const OfficeComment* thread) {
    auto add_message = [&](const std::string& message) {
      const auto spans = internal::FindQuerySpans(message, query, options);
      if (spans.empty()) return;
      const auto [first, last] = spans.front();
      std::size_t begin = first > 40 ? first - 40 : 0;
      std::size_t end = std::min(message.size(), std::max(last, begin + 100));
      while (begin && (message[begin] & 0xc0) == 0x80) --begin;
      while (end < message.size() && (message[end] & 0xc0) == 0x80) ++end;
      match.snippet = (begin ? "..." : "") + message.substr(begin, end - begin);
      if (end < message.size()) match.snippet += "...";
      matches.push_back(match);
    };
    match.kind = SearchMatchKind::Comment;
    match.locator += match.locator.ends_with(':') ? "comment" : ",comment";
    if (match.comment_index) match.locator += "=" + std::to_string(*match.comment_index + 1);
    add_message(text);
    if (!thread) return;
    const auto base = match.locator.size();
    for (std::size_t r = 0; r < thread->replies.size() && matches.size() < options.max_matches; ++r) {
      match.kind = SearchMatchKind::CommentReply;
      match.reply_index = r;
      match.locator.resize(base);
      match.locator += ",reply=" + std::to_string(r + 1);
      add_message(thread->replies[r]);
    }
  };

  if (const auto* word = AsWord()) {
    for (std::size_t i = 0; i < word->blocks.size() && matches.size() < options.max_matches; ++i) {
      const auto& blk = word->blocks[i];
      std::string text;
      if (blk.kind == BlockKind::Paragraph) text = blk.paragraph.PlainText();
      else if (blk.kind == BlockKind::Table) {
        for (const auto& r : blk.table.rows)
          for (const auto& c : r.cells) text.append(c.PlainText()).push_back(' ');
      } else if (blk.kind == BlockKind::TextBox) {
        for (const auto& p : blk.textbox_paragraphs) text.append(p.PlainText()).push_back(' ');
      }
      if (internal::MatchesQuery(text, query, options)) {
        const std::string snippet = (Utf8CodepointCount(text) > 100)
                                        ? (Utf8CodepointSubstr(text, 0, 100) + "...")
                                        : text;
        matches.push_back(SearchMatch{
            .locator = "docx:block=" + std::to_string(i + 1),
            .snippet = snippet,
            .block_index = i});
      }
    }
    if (options.search_comments) {
      for (std::size_t i = 0; i < word->comments.size() && matches.size() < options.max_matches; ++i) {
        const auto& comment = word->comments[i];
        auto block = internal::WordCommentBlock(comment.anchor);
        if (block && *block >= word->blocks.size()) block.reset();
        add_comment({.locator = block ? comment.anchor : "docx:", .block_index = block, .comment_index = i},
                    comment.text, &comment);
      }
    }
  } else if (const auto* workbook = AsWorkbook()) {
    for (std::size_t s = 0; s < workbook->sheets.size() && matches.size() < options.max_matches; ++s) {
      const auto& ws = workbook->sheets[s];
      for (const auto& row : ws.rows) {
        for (const auto& cell : row.cells) {
          const bool formula_hit = options.search_formulas && !cell.formula.empty() &&
                                   internal::MatchesQuery(cell.formula, query, options);
          if (formula_hit || internal::MatchesQuery(cell.DisplayText(), query, options)) {
            matches.push_back(SearchMatch{
                .locator = "xlsx:" + ws.name + "!" + cell.ref,
                .snippet = formula_hit ? cell.FormulaBarText() : std::string(cell.DisplayText()),
                .sheet_index = s,
                .row = cell.row,
                .col = cell.col});
            if (matches.size() >= options.max_matches) break;
          }
        }
        if (matches.size() >= options.max_matches) break;
      }
      if (options.search_comments && matches.size() < options.max_matches) {
        internal::VisitSheetComments(ws, [&](std::optional<std::size_t> index, CellPosition pos, const std::string& text) {
          std::string locator = "xlsx:" + ws.name;
          if (pos.row && pos.col) locator += "!" + CellAddress::Format(pos.row, pos.col);
          add_comment({.locator = std::move(locator), .sheet_index = s, .row = pos.row, .col = pos.col,
                       .comment_index = index}, text, index ? &ws.comments[*index] : nullptr);
          return matches.size() < options.max_matches;
        });
      }
    }
  } else if (const auto* presentation = AsPresentation()) {
    for (std::size_t i = 0; i < presentation->slides.size() && matches.size() < options.max_matches; ++i) {
      const auto& sl = presentation->slides[i];
      std::string text = sl.title;
      for (const auto& el : sl.elements) text.append(" ").append(el.PlainText());
      if (options.search_notes) text.append(" ").append(sl.NotesText());
      if (internal::MatchesQuery(text, query, options)) {
        matches.push_back(SearchMatch{
            .locator = "pptx:slide=" + std::to_string(sl.index),
            .snippet = !sl.title.empty() ? sl.title : Utf8CodepointSubstr(text, 0, 80),
            .slide_index = i});
      }
      if (options.search_comments) {
        for (std::size_t j = 0; j < sl.comments.size() && matches.size() < options.max_matches; ++j) {
          add_comment({.locator = "pptx:slide=" + std::to_string(sl.index), .slide_index = i, .comment_index = j},
                      sl.comments[j].text, &sl.comments[j]);
        }
      }
    }
  }
  return matches;
}

DocumentStats OfficeDocument::Stats() const {
  DocumentStats st;
  st.media_count = media_.size();
  const std::string text = OfficeExporter::ToPlainText(*this);
  st.character_count = text.size();

  bool in_word = false;
  for (std::size_t i = 0; i < text.size();) {
    const auto b = static_cast<unsigned char>(text[i]);
    if (b < 0x80U) {
      if (std::isalnum(b)) {
        if (!in_word) { ++st.word_count; in_word = true; }
      } else {
        in_word = false;
      }
      ++i;
    } else {
      in_word = false;
      ++st.word_count;
      if ((b & 0xE0U) == 0xC0U) i += 2;
      else if ((b & 0xF0U) == 0xE0U) i += 3;
      else if ((b & 0xF8U) == 0xF0U) i += 4;
      else ++i;
    }
  }

  if (const auto* word = AsWord()) {
    for (const auto& b : word->blocks) {
      if (b.kind == BlockKind::Paragraph) ++st.paragraph_count;
      else if (b.kind == BlockKind::Table) ++st.table_count;
    }
    st.comment_count = word->comments.size();
    st.tracked_change_count = word->tracked_changes.size();
  }
  if (const auto* workbook = AsWorkbook()) {
    st.sheet_count = workbook->sheets.size();
    for (const auto& s : workbook->sheets) {
      for (const auto& r : s.rows) st.cell_count += r.cells.size();
      internal::VisitSheetComments(s, [&](std::optional<std::size_t>, CellPosition, const std::string&) {
        ++st.comment_count;
        return true;
      });
    }
  }
  if (const auto* presentation = AsPresentation()) {
    st.slide_count = presentation->slides.size();
    for (const auto& s : presentation->slides) st.comment_count += s.comments.size();
  }
  return st;
}

std::string OfficeDocument::Summary() const {
  const auto st = Stats();
  std::string out = std::string(FormatName(Format())) + " (" + std::string(ProducerName(producer_.producer)) + "): ";
  if (Format() == DocumentFormat::Docx) {
    out += std::to_string(st.paragraph_count) + " paragraphs, " + std::to_string(st.table_count) + " tables";
  } else if (Format() == DocumentFormat::Xlsx) {
    out += std::to_string(st.sheet_count) + " sheets, " + std::to_string(st.cell_count) + " cells";
  } else if (Format() == DocumentFormat::Pptx) {
    out += std::to_string(st.slide_count) + " slides";
  } else {
    out += "empty";
  }
  return out;
}

bool OfficeDocument::SetParagraphText(std::size_t block_index, std::string text) {
  auto* word = AsWord();
  if (!word || block_index >= word->blocks.size()) return false;
  auto& blk = word->blocks[block_index];
  if (blk.kind != BlockKind::Paragraph) return false;
  OfficeRun base_style = blk.paragraph.runs.empty() ? OfficeRun{} : blk.paragraph.runs.front();
  base_style.text = std::move(text);
  base_style.is_insertion = false;
  base_style.is_deletion = false;
  blk.paragraph.runs.clear();
  blk.paragraph.runs.push_back(std::move(base_style));
  return true;
}

std::optional<std::size_t> OfficeDocument::AppendParagraph(std::string text, std::uint32_t heading_level) {
  if (!AsWord()) return std::nullopt;
  auto& w = *AsWord();
  OfficeParagraph p;
  p.heading_level = heading_level;
  p.runs.push_back(OfficeRun{.text = std::move(text), .bold = (heading_level > 0)});
  w.blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(p)});
  return w.blocks.size() - 1;
}

bool OfficeDocument::AcceptAllTrackedChanges() {
  auto* word = AsWord();
  if (!word || word->tracked_changes.empty()) return false;
  auto accept_para = [](OfficeParagraph& p) {
    auto& runs = p.runs;
    runs.erase(std::remove_if(runs.begin(), runs.end(), [](const OfficeRun& r) { return r.is_deletion; }),
               runs.end());
    for (auto& r : runs) r.is_insertion = false;
  };
  auto accept_table = [&](auto&& self, OfficeTable& tbl) -> void {
    for (auto& row : tbl.rows) {
      for (auto& cell : row.cells) {
        for (auto& p : cell.paragraphs) accept_para(p);
        for (auto& nt : cell.nested_tables) self(self, nt);
      }
    }
  };
  for (auto& blk : word->blocks) {
    if (blk.kind == BlockKind::Paragraph) accept_para(blk.paragraph);
    else if (blk.kind == BlockKind::Table) accept_table(accept_table, blk.table);
    else if (blk.kind == BlockKind::TextBox) {
      for (auto& p : blk.textbox_paragraphs) accept_para(p);
    }
  }
  for (auto& hf : word->headers_footers) {
    for (auto& p : hf.paragraphs) accept_para(p);
    for (auto& t : hf.tables) accept_table(accept_table, t);
  }
  for (auto& fn : word->footnotes) for (auto& p : fn.paragraphs) accept_para(p);
  for (auto& en : word->endnotes) for (auto& p : en.paragraphs) accept_para(p);
  word->tracked_changes.clear();
  return true;
}

bool OfficeDocument::RejectAllTrackedChanges() {
  auto* word = AsWord();
  if (!word || word->tracked_changes.empty()) return false;
  auto reject_para = [](OfficeParagraph& p) {
    auto& runs = p.runs;
    runs.erase(std::remove_if(runs.begin(), runs.end(), [](const OfficeRun& r) { return r.is_insertion; }),
               runs.end());
    for (auto& r : runs) r.is_deletion = false;
  };
  auto reject_table = [&](auto&& self, OfficeTable& tbl) -> void {
    for (auto& row : tbl.rows) {
      for (auto& cell : row.cells) {
        for (auto& p : cell.paragraphs) reject_para(p);
        for (auto& nt : cell.nested_tables) self(self, nt);
      }
    }
  };
  for (auto& blk : word->blocks) {
    if (blk.kind == BlockKind::Paragraph) reject_para(blk.paragraph);
    else if (blk.kind == BlockKind::Table) reject_table(reject_table, blk.table);
    else if (blk.kind == BlockKind::TextBox) {
      for (auto& p : blk.textbox_paragraphs) reject_para(p);
    }
  }
  for (auto& hf : word->headers_footers) {
    for (auto& p : hf.paragraphs) reject_para(p);
    for (auto& t : hf.tables) reject_table(reject_table, t);
  }
  for (auto& fn : word->footnotes) for (auto& p : fn.paragraphs) reject_para(p);
  for (auto& en : word->endnotes) for (auto& p : en.paragraphs) reject_para(p);
  word->tracked_changes.clear();
  return true;
}

bool OfficeDocument::SetCellInput(std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                  std::string_view input) {
  auto* workbook = AsWorkbook();
  if (!workbook || sheet_index >= workbook->sheets.size()) return false;
  if (!workbook->sheets[sheet_index].SetCellInput(row, col, input)) return false;
  workbook->RecalculateFormulas();
  return true;
}

std::optional<std::size_t> OfficeDocument::AddWorksheet(std::string name) {
  if (!AsWorkbook()) return std::nullopt;
  auto& wb = *AsWorkbook();
  if (name.empty()) name = DefaultSheetName(wb.sheets.size() + 1);
  wb.sheets.push_back(Worksheet{.name = std::move(name), .sheet_id = std::to_string(wb.sheets.size() + 1)});
  return wb.sheets.size() - 1;
}

bool OfficeDocument::RenameWorksheet(std::size_t sheet_index, std::string new_name) {
  auto* workbook = AsWorkbook();
  if (!workbook || sheet_index >= workbook->sheets.size() || new_name.empty()) return false;
  auto& sheet = workbook->sheets[sheet_index];
  sheet.name = std::move(new_name);
  internal::RemapSheetComments(sheet, [](CellPosition pos) { return pos; });
  return true;
}

std::optional<std::size_t> OfficeDocument::AddSlide(std::string title, std::string body) {
  if (!AsPresentation()) return std::nullopt;
  auto& pres = *AsPresentation();
  Slide s;
  s.index = static_cast<std::uint32_t>(pres.slides.size() + 1);
  s.slide_id = std::to_string(256 + pres.slides.size());
  s.title = title.empty() ? DocumentText(StringVariant::Format(strings::ppt_numbered_slide, s.index),
                                         "Slide " + std::to_string(s.index))
                          : std::move(title);
  s.elements.push_back(SlideElement{
      .kind = SlideElementKind::Title,
      .id = "1",
      .name = DocumentText(strings::ppt_title_name, "Title"),
      .x_pt = 56.0,
      .y_pt = 36.0,
      .width_pt = std::max(320.0, pres.slide_width_pt - 112.0),
      .height_pt = 64.0,
      .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = s.title, .bold = true}}}}});
  if (!body.empty()) {
    s.elements.push_back(SlideElement{
        .kind = SlideElementKind::Body,
        .id = "2",
        .name = DocumentText(strings::ppt_body_name, "Body"),
        .x_pt = 56.0,
        .y_pt = 122.0,
        .width_pt = std::max(320.0, pres.slide_width_pt - 112.0),
        .height_pt = 210.0,
        .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = std::move(body)}}}}});
  }
  pres.slides.push_back(std::move(s));
  return pres.slides.size() - 1;
}

bool OfficeDocument::DeleteSlide(std::size_t slide_index) {
  auto* presentation = AsPresentation();
  if (!presentation || slide_index >= presentation->slides.size() ||
      presentation->slides.size() <= 1) {
    return false;
  }
  presentation->slides.erase(presentation->slides.begin() + static_cast<std::ptrdiff_t>(slide_index));
  for (std::size_t i = 0; i < presentation->slides.size(); ++i) {
    presentation->slides[i].index = static_cast<std::uint32_t>(i + 1);
  }
  return true;
}

bool OfficeDocument::MoveSlide(std::size_t from_index, std::size_t to_index) {
  auto* presentation = AsPresentation();
  if (!presentation || from_index >= presentation->slides.size() ||
      to_index >= presentation->slides.size() || from_index == to_index) {
    return false;
  }
  Slide moved = std::move(presentation->slides[from_index]);
  presentation->slides.erase(presentation->slides.begin() + static_cast<std::ptrdiff_t>(from_index));
  presentation->slides.insert(presentation->slides.begin() + static_cast<std::ptrdiff_t>(to_index),
                               std::move(moved));
  for (std::size_t i = 0; i < presentation->slides.size(); ++i) {
    presentation->slides[i].index = static_cast<std::uint32_t>(i + 1);
  }
  return true;
}

bool OfficeDocument::SetSlideTitle(std::size_t slide_index, std::string title) {
  auto* presentation = AsPresentation();
  if (!presentation || slide_index >= presentation->slides.size()) return false;
  auto& sl = presentation->slides[slide_index];
  sl.title = title;
  for (auto& el : sl.elements) {
    if (el.kind == SlideElementKind::Title) {
      el.paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = title}}}};
      return true;
    }
  }
  return true;
}

bool OfficeDocument::SetSlideBodyText(std::size_t slide_index, std::string body_text) {
  auto* presentation = AsPresentation();
  if (!presentation || slide_index >= presentation->slides.size()) return false;
  auto& sl = presentation->slides[slide_index];
  std::vector<OfficeParagraph> paras;
  std::size_t pos = 0;
  while (pos <= body_text.size()) {
    const std::size_t nl = body_text.find('\n', pos);
    const std::string line = (nl == std::string::npos) ? body_text.substr(pos) : body_text.substr(pos, nl - pos);
    if (!line.empty()) paras.push_back(OfficeParagraph{.runs = {OfficeRun{.text = line}}});
    if (nl == std::string::npos) break;
    pos = nl + 1;
  }
  for (auto& el : sl.elements) {
    if (el.kind == SlideElementKind::Body || el.kind == SlideElementKind::TextBox) {
      el.paragraphs = std::move(paras);
      return true;
    }
  }
  sl.elements.push_back(SlideElement{.kind = SlideElementKind::Body,
                                     .name = DocumentText(strings::ppt_body_name, "Body"),
                                     .paragraphs = std::move(paras)});
  return true;
}

bool OfficeDocument::SetSlideNotes(std::size_t slide_index, std::string notes_text) {
  auto* presentation = AsPresentation();
  if (!presentation || slide_index >= presentation->slides.size()) return false;
  auto& sl = presentation->slides[slide_index];
  sl.notes.clear();
  if (!notes_text.empty()) {
    sl.notes.push_back(OfficeParagraph{.runs = {OfficeRun{.text = std::move(notes_text)}}});
  }
  return true;
}

namespace {

bool ParseHex6Rgb(std::string_view hex, int& r, int& g, int& b) {
  if (hex.size() == 7 && hex.front() == '#') hex.remove_prefix(1);
  if (hex.size() != 6) return false;
  auto hv = [](char ch) -> int {
    if (ch >= '0' && ch <= '9') return ch - '0';
    if (ch >= 'A' && ch <= 'F') return 10 + (ch - 'A');
    if (ch >= 'a' && ch <= 'f') return 10 + (ch - 'a');
    return -1;
  };
  const int r0 = hv(hex[0]), r1 = hv(hex[1]);
  const int g0 = hv(hex[2]), g1 = hv(hex[3]);
  const int b0 = hv(hex[4]), b1 = hv(hex[5]);
  if (r0 < 0 || r1 < 0 || g0 < 0 || g1 < 0 || b0 < 0 || b1 < 0) return false;
  r = (r0 << 4) | r1;
  g = (g0 << 4) | g1;
  b = (b0 << 4) | b1;
  return true;
}

std::string LerpRgbHex(std::string_view a, std::string_view b, double t) {
  int ar = 0, ag = 0, ab = 0, br = 0, bg = 0, bb = 0;
  const bool ok_a = ParseHex6Rgb(a, ar, ag, ab);
  const bool ok_b = ParseHex6Rgb(b, br, bg, bb);
  if (!ok_a && !ok_b) return {};
  if (!ok_a) return std::string(b);
  if (!ok_b) return std::string(a);
  const int rr = std::clamp(static_cast<int>(std::llround(ar + (br - ar) * t)), 0, 255);
  const int rg = std::clamp(static_cast<int>(std::llround(ag + (bg - ag) * t)), 0, 255);
  const int rb = std::clamp(static_cast<int>(std::llround(ab + (bb - ab) * t)), 0, 255);
  char buf[8];
  std::snprintf(buf, sizeof(buf), "%02X%02X%02X", rr, rg, rb);
  return std::string(buf);
}

double LerpAngleShortest(double a, double b, double t) {
  double diff = std::fmod(b - a, 360.0);
  if (diff > 180.0) diff -= 360.0;
  else if (diff < -180.0) diff += 360.0;
  double out = std::fmod(a + diff * t, 360.0);
  if (out < 0.0) out += 360.0;
  return out;
}

std::optional<std::size_t> FindMorphMatch(const Slide& from, const SlideElement& target,
                                          const std::vector<bool>& used) {
  // 1. PowerPoint official "!!" naming convention (matches across kinds)
  if (target.name.size() > 2 && target.name[0] == '!' && target.name[1] == '!') {
    for (std::size_t i = 0; i < from.elements.size(); ++i) {
      if (!used[i] && from.elements[i].name == target.name) return i;
    }
  }
  // 2. Same non-empty name and same element kind
  if (!target.name.empty()) {
    for (std::size_t i = 0; i < from.elements.size(); ++i) {
      if (!used[i] && from.elements[i].kind == target.kind && from.elements[i].name == target.name) return i;
    }
  }
  // 3. Same non-empty shape id and same kind
  if (!target.id.empty()) {
    for (std::size_t i = 0; i < from.elements.size(); ++i) {
      if (!used[i] && from.elements[i].kind == target.kind && from.elements[i].id == target.id) return i;
    }
  }
  // 4. Same placeholder role (Title / Subtitle / Body)
  if (target.kind == SlideElementKind::Title || target.kind == SlideElementKind::Subtitle ||
      target.kind == SlideElementKind::Body) {
    for (std::size_t i = 0; i < from.elements.size(); ++i) {
      if (!used[i] && from.elements[i].kind == target.kind) return i;
    }
  }
  return std::nullopt;
}

} // namespace

Slide Slide::InterpolateMorph(const Slide& from, const Slide& to, double progress) {
  const double t = std::clamp(progress, 0.0, 1.0);
  if (t <= 0.0001) return from;
  if (t >= 0.9999) return to;

  Slide out = to;
  out.elements.clear();
  if (!from.background_rgb.empty() && !to.background_rgb.empty()) {
    out.background_rgb = LerpRgbHex(from.background_rgb, to.background_rgb, t);
  }

  std::vector<bool> used_from(from.elements.size(), false);
  std::vector<SlideElement> morphed_in;
  morphed_in.reserve(to.elements.size());

  for (const auto& dst : to.elements) {
    if (auto mi = FindMorphMatch(from, dst, used_from)) {
      used_from[*mi] = true;
      const auto& src = from.elements[*mi];
      SlideElement el = dst;
      el.x_pt = src.x_pt + (dst.x_pt - src.x_pt) * t;
      el.y_pt = src.y_pt + (dst.y_pt - src.y_pt) * t;
      el.width_pt = src.width_pt + (dst.width_pt - src.width_pt) * t;
      el.height_pt = src.height_pt + (dst.height_pt - src.height_pt) * t;
      el.rotation_deg = LerpAngleShortest(src.rotation_deg, dst.rotation_deg, t);
      el.opacity = std::clamp(src.opacity + (dst.opacity - src.opacity) * t, 0.05, 1.0);
      el.gradient_angle_deg = LerpAngleShortest(src.gradient_angle_deg, dst.gradient_angle_deg, t);
      if (src.font_size_pt && dst.font_size_pt) {
        el.font_size_pt = *src.font_size_pt + (*dst.font_size_pt - *src.font_size_pt) * t;
      }
      if (!src.fill_rgb.empty() && !dst.fill_rgb.empty()) {
        el.fill_rgb = LerpRgbHex(src.fill_rgb, dst.fill_rgb, t);
      }
      if (!src.gradient_end_rgb.empty() && !dst.gradient_end_rgb.empty()) {
        el.gradient_end_rgb = LerpRgbHex(src.gradient_end_rgb, dst.gradient_end_rgb, t);
      }
      if (!src.stroke_rgb.empty() && !dst.stroke_rgb.empty()) {
        el.stroke_rgb = LerpRgbHex(src.stroke_rgb, dst.stroke_rgb, t);
      }
      if (!src.text_rgb.empty() && !dst.text_rgb.empty()) {
        el.text_rgb = LerpRgbHex(src.text_rgb, dst.text_rgb, t);
      }
      if (el.smart_art.has_value()) el.RebuildSmartArtChildren();
      morphed_in.push_back(std::move(el));
    } else {
      // Unmatched incoming element fades in smoothly
      SlideElement entering = dst;
      entering.opacity = std::clamp(dst.opacity * t, 0.05, 1.0);
      morphed_in.push_back(std::move(entering));
    }
  }

  // Unmatched outgoing elements fade out underneath incoming elements
  for (std::size_t i = 0; i < from.elements.size(); ++i) {
    if (used_from[i]) continue;
    SlideElement exiting = from.elements[i];
    exiting.opacity = std::clamp(exiting.opacity * (1.0 - t), 0.05, 1.0);
    out.elements.push_back(std::move(exiting));
  }
  for (auto& el : morphed_in) {
    out.elements.push_back(std::move(el));
  }
  return out;
}

OfficeResult<void> OfficeDocument::Save(const File& destination, WriteOptions options) const {
  auto bytes = SaveToBytes(options);
  if (!bytes.Succeeded()) return OfficeResult<void>::Failure(std::move(bytes.Error()));
  if (!internal::WriteAtomically(destination, bytes.Value())) {
    return OfficeResult<void>::Failure(
        {OfficeErrorCode::IoError, "Failed writing OOXML file: " + destination.Path(), {}, std::nullopt});
  }
  return OfficeResult<void>::Success();
}

Task<OfficeResult<void>> OfficeDocument::SaveAsync(File destination,
                                                   WriteOptions options) const {
  OfficeDocument snapshot = *this;
  auto bytes = co_await RunWorker([doc = std::move(snapshot), opts = options]() {
    return doc.SaveToBytes(opts);
  });
  if (!bytes.Succeeded()) co_return OfficeResult<void>::Failure(std::move(bytes.Error()));
  const auto directory = destination.Parent();
  if (!directory || !(co_await directory->CreateDirectoriesAsync())) {
    co_return OfficeResult<void>::Failure(
        {OfficeErrorCode::IoError, "Cannot access destination directory", {}, std::nullopt});
  }
  internal::TemporaryFile pending(*directory, "tmp");
  if (!(co_await pending.file.WriteBytesAsync(bytes.Value())) || !pending.Commit(destination)) {
    co_return OfficeResult<void>::Failure(
        {OfficeErrorCode::IoError, "Failed writing OOXML file asynchronously: " + destination.Path(),
         {}, std::nullopt});
  }
  co_return OfficeResult<void>::Success();
}

Task<OfficeResult<void>> OfficeDocument::SaveAsync(FileReference destination, WriteOptions options) const {
  return internal::SaveReferenceAsync(*this, std::move(destination), std::move(options), [] {
    return UseApplication().Directories().temporary_directory;
  });
}

} // namespace huxerui::office
