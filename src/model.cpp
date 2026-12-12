#include <huxerui/office/model.h>
#include <huxerui/office/export.h>
#include <huxerui/office/package.h>

#include "internal/number_format.h"
#include "internal/zip.h"

#include <algorithm>
#include <cctype>
#include <cmath>
#include <cstdio>
#include <cstdlib>
#include <limits>

namespace huxerui::office {

namespace {

std::string ToLowerAscii(std::string_view s) {
  std::string out;
  out.reserve(s.size());
  for (unsigned char c : s) {
    out.push_back((c >= 'A' && c <= 'Z') ? static_cast<char>(c - 'A' + 'a') : static_cast<char>(c));
  }
  return out;
}

bool ContainsQuery(std::string_view text, std::string_view query, bool case_sensitive) {
  if (query.empty()) return false;
  if (case_sensitive) return text.find(query) != std::string_view::npos;
  return ToLowerAscii(text).find(ToLowerAscii(query)) != std::string::npos;
}

std::string FormatCleanDouble(double v) {
  if (!std::isfinite(v)) return "#NUM!";
  if (std::fabs(v - std::round(v)) < 1e-12 && std::fabs(v) < 1e15) {
    return std::to_string(static_cast<std::int64_t>(std::llround(v)));
  }
  char buf[64];
  std::snprintf(buf, sizeof(buf), "%.12g", v);
  return buf;
}

// Lightweight recursive-descent Excel/WPS formula evaluator for interactive editing:
// Supports +, -, *, /, parentheses, cell references (A1), ranges (A1:B10),
// and functions SUM, AVERAGE/AVG, MIN, MAX, COUNT, ABS, ROUND.
class FormulaEvaluator {
public:
  FormulaEvaluator(const Worksheet& sheet, std::string_view expr)
      : sheet_(sheet), src_(expr) {}

  struct EvalResult {
    bool ok = false;
    double value = 0.0;
    std::string error_code;
  };

  EvalResult Run() {
    SkipWs();
    if (pos_ < src_.size() && src_[pos_] == '=') ++pos_;
    const double val = ParseExpr();
    SkipWs();
    if (!error_.empty()) return {false, 0.0, error_};
    if (pos_ != src_.size()) return {false, 0.0, "#VALUE!"};
    if (!std::isfinite(val)) return {false, 0.0, "#DIV/0!"};
    return {true, val, {}};
  }

private:
  void SkipWs() {
    while (pos_ < src_.size() && (src_[pos_] == ' ' || src_[pos_] == '\t')) ++pos_;
  }

  double ParseExpr() {
    double lhs = ParseTerm();
    while (error_.empty()) {
      SkipWs();
      if (pos_ < src_.size() && src_[pos_] == '+') {
        ++pos_;
        lhs += ParseTerm();
      } else if (pos_ < src_.size() && src_[pos_] == '-') {
        ++pos_;
        lhs -= ParseTerm();
      } else {
        break;
      }
    }
    return lhs;
  }

  double ParseTerm() {
    double lhs = ParseUnary();
    while (error_.empty()) {
      SkipWs();
      if (pos_ < src_.size() && src_[pos_] == '*') {
        ++pos_;
        lhs *= ParseUnary();
      } else if (pos_ < src_.size() && src_[pos_] == '/') {
        ++pos_;
        const double rhs = ParseUnary();
        if (std::fabs(rhs) < 1e-18) {
          error_ = "#DIV/0!";
          return 0.0;
        }
        lhs /= rhs;
      } else {
        break;
      }
    }
    return lhs;
  }

  double ParseUnary() {
    SkipWs();
    if (pos_ < src_.size() && src_[pos_] == '-') {
      ++pos_;
      return -ParseUnary();
    }
    if (pos_ < src_.size() && src_[pos_] == '+') {
      ++pos_;
      return ParseUnary();
    }
    return ParsePrimary();
  }

  std::vector<double> ReadRangeValues(std::string_view range_str) {
    std::vector<double> vals;
    const std::size_t colon = range_str.find(':');
    if (colon == std::string_view::npos) {
      if (auto rc = CellAddress::Parse(range_str)) {
        if (const OfficeCell* c = sheet_.CellAt(rc->first, rc->second)) {
          if (c->numeric_value.has_value()) vals.push_back(*c->numeric_value);
        }
      }
      return vals;
    }
    auto a = CellAddress::Parse(range_str.substr(0, colon));
    auto b = CellAddress::Parse(range_str.substr(colon + 1));
    if (!a || !b) {
      error_ = "#REF!";
      return vals;
    }
    const std::uint32_t r1 = std::min(a->first, b->first);
    const std::uint32_t r2 = std::max(a->first, b->first);
    const std::uint32_t c1 = std::min(a->second, b->second);
    const std::uint32_t c2 = std::max(a->second, b->second);
    for (const auto& row : sheet_.rows) {
      if (row.row_index < r1 || row.row_index > r2) continue;
      for (const auto& cell : row.cells) {
        if (cell.col >= c1 && cell.col <= c2 && cell.numeric_value.has_value()) {
          vals.push_back(*cell.numeric_value);
        }
      }
    }
    return vals;
  }

  double ParseFunction(std::string_view fn_name) {
    const std::string fn = ToLowerAscii(fn_name);
    if (pos_ >= src_.size() || src_[pos_] != '(') {
      error_ = "#NAME?";
      return 0.0;
    }
    ++pos_; // '('

    std::vector<double> args;
    while (pos_ < src_.size() && error_.empty()) {
      SkipWs();
      if (pos_ < src_.size() && src_[pos_] == ')') {
        ++pos_;
        break;
      }
      // Check if argument is a cell range like A1:B5
      const std::size_t save = pos_;
      std::size_t scan = pos_;
      while (scan < src_.size() && src_[scan] != ',' && src_[scan] != ')' && src_[scan] != '+' &&
             src_[scan] != '-' && src_[scan] != '*' && src_[scan] != '/' && src_[scan] != '(') {
        ++scan;
      }
      const std::string_view token = src_.substr(save, scan - save);
      if (token.find(':') != std::string_view::npos) {
        pos_ = scan;
        auto rv = ReadRangeValues(token);
        args.insert(args.end(), rv.begin(), rv.end());
      } else {
        args.push_back(ParseExpr());
      }
      SkipWs();
      if (pos_ < src_.size() && src_[pos_] == ',') {
        ++pos_;
      } else if (pos_ < src_.size() && src_[pos_] == ')') {
        ++pos_;
        break;
      } else {
        error_ = "#VALUE!";
        return 0.0;
      }
    }

    if (!error_.empty()) return 0.0;
    if (fn == "sum") {
      double s = 0.0;
      for (double v : args) s += v;
      return s;
    }
    if (fn == "average" || fn == "avg") {
      if (args.empty()) {
        error_ = "#DIV/0!";
        return 0.0;
      }
      double s = 0.0;
      for (double v : args) s += v;
      return s / static_cast<double>(args.size());
    }
    if (fn == "min") {
      if (args.empty()) return 0.0;
      return *std::min_element(args.begin(), args.end());
    }
    if (fn == "max") {
      if (args.empty()) return 0.0;
      return *std::max_element(args.begin(), args.end());
    }
    if (fn == "count") {
      return static_cast<double>(args.size());
    }
    if (fn == "abs" && !args.empty()) {
      return std::fabs(args[0]);
    }
    if (fn == "round" && !args.empty()) {
      const int digits = (args.size() >= 2) ? static_cast<int>(args[1]) : 0;
      const double factor = std::pow(10.0, digits);
      return std::round(args[0] * factor) / factor;
    }
    error_ = "#NAME?";
    return 0.0;
  }

  double ParsePrimary() {
    SkipWs();
    if (pos_ >= src_.size()) {
      error_ = "#VALUE!";
      return 0.0;
    }
    if (src_[pos_] == '(') {
      ++pos_;
      const double v = ParseExpr();
      SkipWs();
      if (pos_ >= src_.size() || src_[pos_] != ')') {
        error_ = "#VALUE!";
        return 0.0;
      }
      ++pos_;
      return v;
    }

    // Number literal
    if ((src_[pos_] >= '0' && src_[pos_] <= '9') || src_[pos_] == '.') {
      const std::string sub(src_.substr(pos_));
      char* end = nullptr;
      const double v = std::strtod(sub.c_str(), &end);
      if (end == sub.c_str()) {
        error_ = "#VALUE!";
        return 0.0;
      }
      pos_ += static_cast<std::size_t>(end - sub.c_str());
      return v;
    }

    // Identifier: function name or cell reference (e.g. SUM, B2, $A$1)
    const std::size_t start = pos_;
    while (pos_ < src_.size() &&
           (std::isalnum(static_cast<unsigned char>(src_[pos_])) || src_[pos_] == '$' ||
            src_[pos_] == '_')) {
      ++pos_;
    }
    const std::string_view ident = src_.substr(start, pos_ - start);
    if (ident.empty()) {
      error_ = "#VALUE!";
      return 0.0;
    }
    SkipWs();
    if (pos_ < src_.size() && src_[pos_] == '(') {
      return ParseFunction(ident);
    }
    if (auto rc = CellAddress::Parse(ident)) {
      if (const OfficeCell* c = sheet_.CellAt(rc->first, rc->second)) {
        if (c->type == CellValueType::Error) {
          error_ = c->raw_value.empty() ? "#VALUE!" : c->raw_value;
          return 0.0;
        }
        return c->numeric_value.value_or(0.0);
      }
      return 0.0;
    }
    error_ = "#NAME?";
    return 0.0;
  }

  const Worksheet& sheet_;
  std::string_view src_;
  std::size_t pos_ = 0;
  std::string error_;
};

} // namespace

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

std::optional<std::pair<std::uint32_t, std::uint32_t>> CellAddress::Parse(std::string_view ref) {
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
  return std::pair<std::uint32_t, std::uint32_t>{row, col};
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
    if (!r.text.empty()) return false;
  }
  return true;
}

std::string OfficeTableCell::PlainText(bool include_deletions) const {
  std::string out;
  for (std::size_t i = 0; i < paragraphs.size(); ++i) {
    if (i > 0) out.push_back('\n');
    out.append(paragraphs[i].PlainText(include_deletions));
  }
  return out;
}

std::size_t OfficeTable::ColCount() const noexcept {
  std::size_t cols = 0;
  for (const auto& row : rows) {
    std::size_t c = 0;
    for (const auto& cell : row.cells) c += std::max<std::uint32_t>(1, cell.col_span);
    cols = std::max(cols, c);
  }
  return cols;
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
  for (const auto& r : rows) {
    if (r.row_index == row) {
      for (const auto& c : r.cells) {
        if (c.col == col) return &c;
      }
      return nullptr;
    }
  }
  return nullptr;
}

OfficeCell* Worksheet::MutableCellAt(std::uint32_t row, std::uint32_t col) noexcept {
  for (auto& r : rows) {
    if (r.row_index == row) {
      for (auto& c : r.cells) {
        if (c.col == col) return &c;
      }
      return nullptr;
    }
  }
  return nullptr;
}

const OfficeCell* Worksheet::CellByRef(std::string_view a1_ref) const noexcept {
  if (auto rc = CellAddress::Parse(a1_ref)) return CellAt(rc->first, rc->second);
  return nullptr;
}

void Worksheet::SetCellInput(std::uint32_t row, std::uint32_t col, std::string_view input) {
  if (row == 0 || col == 0) return;

  // Locate or insert SheetRow in sorted order
  auto row_it = std::lower_bound(rows.begin(), rows.end(), row,
                                 [](const SheetRow& r, std::uint32_t idx) { return r.row_index < idx; });
  if (input.empty()) {
    if (row_it != rows.end() && row_it->row_index == row) {
      auto& cells = row_it->cells;
      cells.erase(std::remove_if(cells.begin(), cells.end(),
                                 [col](const OfficeCell& c) { return c.col == col; }),
                  cells.end());
      if (cells.empty()) rows.erase(row_it);
    }
    RecalculateFormulas();
    return;
  }

  if (row_it == rows.end() || row_it->row_index != row) {
    row_it = rows.insert(row_it, SheetRow{.row_index = row});
  }

  auto& cells = row_it->cells;
  auto cell_it = std::lower_bound(cells.begin(), cells.end(), col,
                                  [](const OfficeCell& c, std::uint32_t ci) { return c.col < ci; });
  if (cell_it == cells.end() || cell_it->col != col) {
    cell_it = cells.insert(cell_it, OfficeCell{.row = row, .col = col, .ref = CellAddress::Format(row, col)});
  }

  OfficeCell& cell = *cell_it;
  cell.formula.clear();
  cell.numeric_value.reset();
  cell.bool_value.reset();
  cell.has_cached_value = false;

  if (input.front() == '=') {
    cell.type = CellValueType::Formula;
    cell.formula = std::string(input.substr(1));
    FormulaEvaluator eval(*this, input);
    const auto res = eval.Run();
    if (res.ok) {
      cell.numeric_value = res.value;
      cell.raw_value = FormatCleanDouble(res.value);
      cell.formatted_value = cell.raw_value;
      cell.has_cached_value = true;
    } else {
      cell.type = CellValueType::Error;
      cell.raw_value = res.error_code;
      cell.formatted_value = res.error_code;
      cell.has_cached_value = true;
    }
  } else if (ToLowerAscii(input) == "true" || ToLowerAscii(input) == "false") {
    const bool b = (ToLowerAscii(input) == "true");
    cell.type = CellValueType::Boolean;
    cell.bool_value = b;
    cell.raw_value = b ? "TRUE" : "FALSE";
    cell.formatted_value = cell.raw_value;
  } else {
    const std::string tmp(input);
    char* end = nullptr;
    const double v = std::strtod(tmp.c_str(), &end);
    if (end != tmp.c_str() && *end == '\0' && std::isfinite(v)) {
      cell.type = CellValueType::Number;
      cell.numeric_value = v;
      cell.raw_value = FormatCleanDouble(v);
      cell.formatted_value = cell.raw_value;
    } else {
      cell.type = CellValueType::String;
      cell.raw_value = tmp;
      cell.formatted_value = tmp;
    }
  }

  max_row = std::max(max_row, row);
  max_col = std::max(max_col, col);
  RecalculateFormulas();
}

void Worksheet::RecalculateFormulas() {
  formula_count = 0;
  formula_error_count = 0;
  // Two passes to resolve simple 1-level formula dependencies cleanly
  for (int pass = 0; pass < 2; ++pass) {
    formula_count = 0;
    formula_error_count = 0;
    for (auto& r : rows) {
      for (auto& c : r.cells) {
        if (!c.formula.empty()) {
          ++formula_count;
          FormulaEvaluator eval(*this, c.formula);
          const auto res = eval.Run();
          if (res.ok) {
            c.type = CellValueType::Formula;
            c.numeric_value = res.value;
            c.raw_value = FormatCleanDouble(res.value);
            c.formatted_value = !c.number_format.empty()
                                    ? internal::FormatExcelNumber(res.value, 0, c.number_format, false)
                                    : c.raw_value;
            c.has_cached_value = true;
          } else {
            c.type = CellValueType::Error;
            c.numeric_value.reset();
            c.raw_value = res.error_code;
            c.formatted_value = res.error_code;
            ++formula_error_count;
          }
        } else if (c.type == CellValueType::Error) {
          ++formula_error_count;
        }
      }
    }
  }
}

void Worksheet::InsertRow(std::uint32_t row_index) {
  if (row_index == 0) row_index = 1;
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

std::string Slide::NotesText() const {
  std::string out;
  for (std::size_t i = 0; i < notes.size(); ++i) {
    if (i > 0) out.push_back('\n');
    out.append(notes[i].PlainText());
  }
  return out;
}

OfficeResult<OfficeDocument> OfficeDocument::Open(const huxerui::File& file, ParseOptions options) {
  auto pkg = OfficePackage::Open(file, options.open);
  if (!pkg.Succeeded()) return OfficeResult<OfficeDocument>::Failure(std::move(pkg.Error()));
  return pkg.Value().ReadDocument(options);
}

OfficeResult<OfficeDocument> OfficeDocument::Open(std::span<const std::byte> bytes, ParseOptions options) {
  auto pkg = OfficePackage::Open(bytes, options.open);
  if (!pkg.Succeeded()) return OfficeResult<OfficeDocument>::Failure(std::move(pkg.Error()));
  return pkg.Value().ReadDocument(options);
}

huxerui::Task<OfficeResult<OfficeDocument>> OfficeDocument::OpenAsync(huxerui::File file,
                                                                      ParseOptions options) {
  co_return co_await huxerui::RunWorker([f = std::move(file), opts = std::move(options)]() {
    return OfficeDocument::Open(f, opts);
  });
}

huxerui::Task<OfficeResult<OfficeDocument>> OfficeDocument::OpenAsync(huxerui::FileReference file,
                                                                      ParseOptions options) {
  auto pkg = co_await OfficePackage::OpenAsync(std::move(file), options.open);
  if (!pkg.Succeeded()) co_return OfficeResult<OfficeDocument>::Failure(std::move(pkg.Error()));
  co_return co_await pkg.Value().ReadDocumentAsync(std::move(options));
}

OfficeDocument OfficeDocument::CreateWord(std::string title) {
  OfficeDocument doc;
  doc.format_ = DocumentFormat::Docx;
  doc.producer_.producer = DocumentProducer::LibOffice;
  doc.metadata_.title = std::move(title);
  auto& w = doc.EnsureWord();
  w.sections.push_back(PageSetup{});
  w.blocks.push_back(DocumentBlock{
      .kind = BlockKind::Paragraph,
      .paragraph = OfficeParagraph{.runs = {OfficeRun{.text = doc.metadata_.title, .bold = true}},
                                   .heading_level = 1}});
  return doc;
}

OfficeDocument OfficeDocument::CreateWorkbook(std::string title) {
  OfficeDocument doc;
  doc.format_ = DocumentFormat::Xlsx;
  doc.producer_.producer = DocumentProducer::LibOffice;
  doc.metadata_.title = std::move(title);
  auto& wb = doc.EnsureWorkbook();
  wb.sheets.push_back(Worksheet{.name = "Sheet1", .sheet_id = "1"});
  return doc;
}

OfficeDocument OfficeDocument::CreatePresentation(std::string title) {
  OfficeDocument doc;
  doc.format_ = DocumentFormat::Pptx;
  doc.producer_.producer = DocumentProducer::LibOffice;
  doc.metadata_.title = std::move(title);
  auto& p = doc.EnsurePresentation();
  p.slides.push_back(Slide{.index = 1, .slide_id = "256", .title = doc.metadata_.title});
  return doc;
}

WordDocument& OfficeDocument::EnsureWord() {
  format_ = DocumentFormat::Docx;
  if (!word_) word_.emplace();
  return *word_;
}

Workbook& OfficeDocument::EnsureWorkbook() {
  format_ = DocumentFormat::Xlsx;
  if (!workbook_) workbook_.emplace();
  return *workbook_;
}

Presentation& OfficeDocument::EnsurePresentation() {
  format_ = DocumentFormat::Pptx;
  if (!presentation_) presentation_.emplace();
  return *presentation_;
}

const MediaAsset* OfficeDocument::FindMedia(std::string_view id) const noexcept {
  for (const auto& m : media_) if (m.id == id) return &m;
  return nullptr;
}

std::vector<SearchMatch> OfficeDocument::Search(std::string_view query, SearchOptions options) const {
  std::vector<SearchMatch> matches;
  if (query.empty()) return matches;

  if (format_ == DocumentFormat::Docx && word_) {
    for (std::size_t i = 0; i < word_->blocks.size() && matches.size() < options.max_matches; ++i) {
      const auto& blk = word_->blocks[i];
      std::string text;
      if (blk.kind == BlockKind::Paragraph) text = blk.paragraph.PlainText();
      else if (blk.kind == BlockKind::Table) {
        for (const auto& r : blk.table.rows)
          for (const auto& c : r.cells) text.append(c.PlainText()).push_back(' ');
      } else if (blk.kind == BlockKind::TextBox) {
        for (const auto& p : blk.textbox_paragraphs) text.append(p.PlainText()).push_back(' ');
      }
      if (ContainsQuery(text, query, options.case_sensitive)) {
        matches.push_back(SearchMatch{
            .locator = "docx:block=" + std::to_string(i + 1),
            .snippet = text.size() > 100 ? (text.substr(0, 100) + "...") : text,
            .block_index = i});
      }
    }
  } else if (format_ == DocumentFormat::Xlsx && workbook_) {
    for (std::size_t s = 0; s < workbook_->sheets.size() && matches.size() < options.max_matches; ++s) {
      const auto& ws = workbook_->sheets[s];
      for (const auto& row : ws.rows) {
        for (const auto& cell : row.cells) {
          const bool hit = ContainsQuery(cell.DisplayText(), query, options.case_sensitive) ||
                           (options.search_formulas &&
                            ContainsQuery(cell.formula, query, options.case_sensitive));
          if (hit) {
            matches.push_back(SearchMatch{
                .locator = "xlsx:" + ws.name + "!" + cell.ref,
                .snippet = std::string(cell.DisplayText()),
                .sheet_index = s,
                .row = cell.row,
                .col = cell.col});
            if (matches.size() >= options.max_matches) break;
          }
        }
        if (matches.size() >= options.max_matches) break;
      }
    }
  } else if (format_ == DocumentFormat::Pptx && presentation_) {
    for (std::size_t i = 0; i < presentation_->slides.size() && matches.size() < options.max_matches; ++i) {
      const auto& sl = presentation_->slides[i];
      std::string text = sl.title;
      for (const auto& el : sl.elements) text.append(" ").append(el.PlainText());
      if (options.search_notes) text.append(" ").append(sl.NotesText());
      if (ContainsQuery(text, query, options.case_sensitive)) {
        matches.push_back(SearchMatch{
            .locator = "pptx:slide=" + std::to_string(sl.index),
            .snippet = !sl.title.empty() ? sl.title : (text.size() > 80 ? text.substr(0, 80) : text),
            .slide_index = i});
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

  if (word_) {
    for (const auto& b : word_->blocks) {
      if (b.kind == BlockKind::Paragraph) ++st.paragraph_count;
      else if (b.kind == BlockKind::Table) ++st.table_count;
    }
    st.comment_count = word_->comments.size();
    st.tracked_change_count = word_->tracked_changes.size();
  }
  if (workbook_) {
    st.sheet_count = workbook_->sheets.size();
    for (const auto& s : workbook_->sheets) {
      for (const auto& r : s.rows) st.cell_count += r.cells.size();
      st.comment_count += s.comments.size();
    }
  }
  if (presentation_) {
    st.slide_count = presentation_->slides.size();
    for (const auto& s : presentation_->slides) st.comment_count += s.comments.size();
  }
  return st;
}

std::string OfficeDocument::Summary() const {
  const auto st = Stats();
  std::string out = std::string(FormatName(format_)) + " (" + std::string(ProducerName(producer_.producer)) + "): ";
  if (format_ == DocumentFormat::Docx) {
    out += std::to_string(st.paragraph_count) + " paragraphs, " + std::to_string(st.table_count) + " tables";
  } else if (format_ == DocumentFormat::Xlsx) {
    out += std::to_string(st.sheet_count) + " sheets, " + std::to_string(st.cell_count) + " cells";
  } else if (format_ == DocumentFormat::Pptx) {
    out += std::to_string(st.slide_count) + " slides";
  } else {
    out += "empty";
  }
  return out;
}

bool OfficeDocument::SetParagraphText(std::size_t block_index, std::string text) {
  if (!word_ || block_index >= word_->blocks.size()) return false;
  auto& blk = word_->blocks[block_index];
  if (blk.kind != BlockKind::Paragraph) return false;
  OfficeRun base_style = blk.paragraph.runs.empty() ? OfficeRun{} : blk.paragraph.runs.front();
  base_style.text = std::move(text);
  base_style.is_insertion = false;
  base_style.is_deletion = false;
  blk.paragraph.runs.clear();
  blk.paragraph.runs.push_back(std::move(base_style));
  return true;
}

std::size_t OfficeDocument::AppendParagraph(std::string text, std::uint32_t heading_level) {
  auto& w = EnsureWord();
  OfficeParagraph p;
  p.heading_level = heading_level;
  p.runs.push_back(OfficeRun{.text = std::move(text), .bold = (heading_level > 0)});
  w.blocks.push_back(DocumentBlock{.kind = BlockKind::Paragraph, .paragraph = std::move(p)});
  return w.blocks.size() - 1;
}

bool OfficeDocument::AcceptAllTrackedChanges() {
  if (!word_ || word_->tracked_changes.empty()) return false;
  for (auto& blk : word_->blocks) {
    if (blk.kind != BlockKind::Paragraph) continue;
    auto& runs = blk.paragraph.runs;
    runs.erase(std::remove_if(runs.begin(), runs.end(), [](const OfficeRun& r) { return r.is_deletion; }),
               runs.end());
    for (auto& r : runs) r.is_insertion = false;
  }
  word_->tracked_changes.clear();
  return true;
}

bool OfficeDocument::RejectAllTrackedChanges() {
  if (!word_ || word_->tracked_changes.empty()) return false;
  for (auto& blk : word_->blocks) {
    if (blk.kind != BlockKind::Paragraph) continue;
    auto& runs = blk.paragraph.runs;
    runs.erase(std::remove_if(runs.begin(), runs.end(), [](const OfficeRun& r) { return r.is_insertion; }),
               runs.end());
    for (auto& r : runs) r.is_deletion = false;
  }
  word_->tracked_changes.clear();
  return true;
}

bool OfficeDocument::SetCellInput(std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                  std::string_view input) {
  if (!workbook_ || sheet_index >= workbook_->sheets.size()) return false;
  workbook_->sheets[sheet_index].SetCellInput(row, col, input);
  return true;
}

std::size_t OfficeDocument::AddWorksheet(std::string name) {
  auto& wb = EnsureWorkbook();
  if (name.empty()) name = "Sheet" + std::to_string(wb.sheets.size() + 1);
  wb.sheets.push_back(Worksheet{.name = std::move(name), .sheet_id = std::to_string(wb.sheets.size() + 1)});
  return wb.sheets.size() - 1;
}

bool OfficeDocument::RenameWorksheet(std::size_t sheet_index, std::string new_name) {
  if (!workbook_ || sheet_index >= workbook_->sheets.size() || new_name.empty()) return false;
  workbook_->sheets[sheet_index].name = std::move(new_name);
  return true;
}

std::size_t OfficeDocument::AddSlide(std::string title, std::string body) {
  auto& pres = EnsurePresentation();
  Slide s;
  s.index = static_cast<std::uint32_t>(pres.slides.size() + 1);
  s.slide_id = std::to_string(256 + pres.slides.size());
  s.title = title.empty() ? ("Slide " + std::to_string(s.index)) : std::move(title);
  if (!body.empty()) {
    s.elements.push_back(SlideElement{
        .kind = SlideElementKind::Body,
        .name = "Body",
        .paragraphs = {OfficeParagraph{.runs = {OfficeRun{.text = std::move(body)}}}}});
  }
  pres.slides.push_back(std::move(s));
  return pres.slides.size() - 1;
}

bool OfficeDocument::DeleteSlide(std::size_t slide_index) {
  if (!presentation_ || slide_index >= presentation_->slides.size() ||
      presentation_->slides.size() <= 1) {
    return false;
  }
  presentation_->slides.erase(presentation_->slides.begin() + static_cast<std::ptrdiff_t>(slide_index));
  for (std::size_t i = 0; i < presentation_->slides.size(); ++i) {
    presentation_->slides[i].index = static_cast<std::uint32_t>(i + 1);
  }
  return true;
}

bool OfficeDocument::MoveSlide(std::size_t from_index, std::size_t to_index) {
  if (!presentation_ || from_index >= presentation_->slides.size() ||
      to_index >= presentation_->slides.size() || from_index == to_index) {
    return false;
  }
  Slide moved = std::move(presentation_->slides[from_index]);
  presentation_->slides.erase(presentation_->slides.begin() + static_cast<std::ptrdiff_t>(from_index));
  presentation_->slides.insert(presentation_->slides.begin() + static_cast<std::ptrdiff_t>(to_index),
                               std::move(moved));
  for (std::size_t i = 0; i < presentation_->slides.size(); ++i) {
    presentation_->slides[i].index = static_cast<std::uint32_t>(i + 1);
  }
  return true;
}

bool OfficeDocument::SetSlideTitle(std::size_t slide_index, std::string title) {
  if (!presentation_ || slide_index >= presentation_->slides.size()) return false;
  auto& sl = presentation_->slides[slide_index];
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
  if (!presentation_ || slide_index >= presentation_->slides.size()) return false;
  auto& sl = presentation_->slides[slide_index];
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
  sl.elements.push_back(SlideElement{.kind = SlideElementKind::Body, .name = "Body", .paragraphs = std::move(paras)});
  return true;
}

bool OfficeDocument::SetSlideNotes(std::size_t slide_index, std::string notes_text) {
  if (!presentation_ || slide_index >= presentation_->slides.size()) return false;
  auto& sl = presentation_->slides[slide_index];
  sl.notes.clear();
  if (!notes_text.empty()) {
    sl.notes.push_back(OfficeParagraph{.runs = {OfficeRun{.text = std::move(notes_text)}}});
  }
  return true;
}

OfficeResult<void> OfficeDocument::Save(const huxerui::File& destination, WriteOptions options) const {
  auto bytes = SaveToBytes(options);
  if (!bytes.Succeeded()) return OfficeResult<void>::Failure(std::move(bytes.Error()));
  if (!destination.WriteBytes(bytes.Value())) {
    return OfficeResult<void>::Failure(
        {OfficeErrorCode::IoError, "Failed writing OOXML file: " + destination.Path(), {}, std::nullopt});
  }
  return OfficeResult<void>::Success();
}

huxerui::Task<OfficeResult<void>> OfficeDocument::SaveAsync(huxerui::File destination,
                                                            WriteOptions options) const {
  OfficeDocument snapshot = *this;
  auto bytes = co_await huxerui::RunWorker([doc = std::move(snapshot), opts = options]() {
    return doc.SaveToBytes(opts);
  });
  if (!bytes.Succeeded()) co_return OfficeResult<void>::Failure(std::move(bytes.Error()));
  const bool ok = co_await destination.WriteBytesAsync(bytes.Value());
  if (!ok) {
    co_return OfficeResult<void>::Failure(
        {OfficeErrorCode::IoError, "Failed writing OOXML file asynchronously: " + destination.Path(),
         {}, std::nullopt});
  }
  co_return OfficeResult<void>::Success();
}

} // namespace huxerui::office
