#include "spreadsheet/references.h"

#include "core/text_util.h"

#include <algorithm>
#include <cctype>

namespace huxerui::office::internal {

namespace {

bool NameChar(unsigned char ch) {
  return std::isalnum(ch) || ch == '_' || ch == '.' || ch >= 128;
}

std::size_t TokenEnd(std::string_view text, std::size_t pos) {
  const char first = text[pos];
  if (first == '"' || first == '\'') {
    while (++pos < text.size()) {
      if (text[pos] != first) continue;
      if (pos + 1 == text.size() || text[pos + 1] != first) return pos + 1;
      ++pos;
    }
  } else if (first == '[') {
    int depth = 1;
    while (++pos < text.size()) {
      if (text[pos] == '[') ++depth;
      if (text[pos] == ']' && --depth == 0) return pos + 1;
    }
  } else {
    while (pos < text.size() && (NameChar(text[pos]) || text[pos] == '$')) ++pos;
  }
  return pos;
}

std::string Unquote(std::string_view token) {
  if (token.size() < 2 || token.front() != '\'' || token.back() != '\'') return std::string(token);
  std::string name;
  for (std::size_t i = 1; i + 1 < token.size(); ++i) {
    name += token[i];
    if (token[i] == '\'' && token[i + 1] == '\'') ++i;
  }
  return name;
}

std::string Qualifier(std::string_view name) {
  if (!name.empty() && !std::isdigit(static_cast<unsigned char>(name.front())) &&
      std::ranges::all_of(name, [](unsigned char c) { return c < 128 && NameChar(c); })) {
    return std::string(name) + "!";
  }
  std::string out = "'";
  for (char c : name) {
    out += c;
    if (c == '\'') out += c;
  }
  return out + "'!";
}

struct Change {
  std::string sheet;
  std::string_view rename;
  SheetAxis axis = SheetAxis::Row;
  std::uint32_t at = 0;
  int delta = 0;

  bool Shift(std::uint32_t& a, std::uint32_t& b) const {
    if (a > b) return Shift(b, a);
    if (delta < 0 && a == at && b == at) return false;
    if (delta > 0) {
      if (a >= at) ++a;
      if (b >= at) ++b;
    } else {
      if (a > at) --a;
      if (b >= at) --b;
    }
    return b <= (axis == SheetAxis::Row ? 1048576U : 16384U);
  }

  std::string Move(std::string_view ref) const {
    const auto colon = ref.find(':');
    auto start = CellAddress::Parse(ref.substr(0, colon));
    auto end = colon == ref.npos ? start : CellAddress::Parse(ref.substr(colon + 1));
    if (!start || !end || start->row > 1048576U || end->row > 1048576U ||
        start->col > 16384U || end->col > 16384U) return std::string(ref);
    auto field = axis == SheetAxis::Row ? &CellPosition::row : &CellPosition::col;
    if ((*start).*field < at && (*end).*field < at) return std::string(ref);
    if (!Shift((*start).*field, (*end).*field)) return "#REF!";
    auto format = [](CellPosition p, std::string_view old) {
      std::string value = old.starts_with('$') ? "$" : "";
      value += CellAddress::ColumnToLetters(p.col);
      if (old.find('$', 1) != old.npos) value += '$';
      return value + std::to_string(p.row);
    };
    auto result = format(*start, ref.substr(0, colon));
    if (colon != ref.npos) result += ":" + format(*end, ref.substr(colon + 1));
    return result;
  }

  void Rewrite(std::string& expression, bool local) const {
    if (expression.empty() || (!delta && expression.find('!') == expression.npos)) return;
    const std::string_view s(expression);
    std::string out;
    for (std::size_t i = 0; i < s.size();) {
      const auto start = i;
      const auto token_end = TokenEnd(s, i);
      if (token_end == i) {
        out += s[i++];
        continue;
      }
      const auto token = s.substr(i, token_end - i);
      i = token_end;
      if (token.front() == '"' || token.front() == '[' || (i < s.size() && s[i] == '(')) {
        out += token;
        continue;
      }

      const bool qualified = i < s.size() && s[i] == '!';
      const bool external = start && (s[start - 1] == ']' || s[start - 1] == '#');
      bool matches = local;
      if (qualified) {
        matches = !external && ToLowerAscii(Unquote(token)) == sheet;
        ++i;
      }
      const auto cell_start = qualified ? i : start;
      if (qualified && i < s.size()) i = TokenEnd(s, i);
      if (i < s.size() && s[i] == ':' && i + 1 < s.size()) {
        auto range_end = TokenEnd(s, i + 1);
        if (range_end == s.size() || s[range_end] != '!') i = range_end;
      }
      auto ref = s.substr(cell_start, i - cell_start);
      if (qualified && matches && !delta) {
        out += rename.empty() ? "#REF!" : Qualifier(rename) + std::string(ref);
      } else if (matches && delta && !external) {
        auto moved = Move(ref);
        if (qualified && moved != "#REF!") out += s.substr(start, cell_start - start);
        out += moved;
      } else {
        out += s.substr(start, i - start);
      }
    }
    expression = std::move(out);
  }

  void Apply(Workbook& book, std::size_t index) const {
    for (auto& name : book.defined_names) Rewrite(name.formula, name.local_sheet_id == index);
    for (std::size_t i = 0; i < book.sheets.size(); ++i) {
      auto& ws = book.sheets[i];
      const bool local = i == index;
      for (auto& row : ws.rows) {
        for (auto& cell : row.cells) {
          if (!cell.formula.empty()) Rewrite(cell.formula, local);
        }
      }
      for (auto& rule : ws.validations) {
        Rewrite(rule.formula1, local);
        Rewrite(rule.formula2, local);
      }
      for (auto& rule : ws.conditional_rules) Rewrite(rule.formula_expr, local);
      for (auto& chart : ws.charts) Rewrite(chart.source_range, local);
      for (auto& pivot : ws.pivot_tables) Rewrite(pivot.source_range, pivot.source_sheet_index == index);
      for (auto& spark : ws.sparklines) {
        Rewrite(spark.data_range, local);
        Rewrite(spark.target_cell, local);
      }
      Rewrite(ws.print_area_ref, local);
      Rewrite(ws.auto_filter_ref, local);
    }
  }
};

} // namespace

bool AvailableSheetName(const Workbook& book, std::string_view name, const Worksheet* except) {
  if (name.empty() || name.find_first_of("[]:*?/\\") != name.npos || name.front() == '\'' || name.back() == '\'') {
    return false;
  }
  const auto wanted = ToLowerAscii(name);
  return std::ranges::none_of(book.sheets, [&](const auto& ws) {
    return &ws != except && ToLowerAscii(ws.name) == wanted;
  });
}

void RetargetSheet(Workbook& book, std::size_t index, std::string_view new_name) {
  Change{ToLowerAscii(book.sheets[index].name), new_name}.Apply(book, index);
}

void ShiftReferences(Workbook& book, std::size_t index, SheetAxis axis, std::uint32_t at, int delta) {
  auto& ws = book.sheets[index];
  const Change change{ToLowerAscii(ws.name), {}, axis, at, delta};
  change.Apply(book, index);
  auto removed = [&](auto& range) {
    return axis == SheetAxis::Row ? !change.Shift(range.start_row, range.end_row)
                                  : !change.Shift(range.start_col, range.end_col);
  };
  std::erase_if(ws.validations, removed);
  std::erase_if(ws.conditional_rules, removed);
  std::erase_if(ws.merged_ranges, [&](MergedRange& range) {
    if (removed(range)) return true;
    range.ref = CellAddress::Format(range.start_row, range.start_col) + ":" +
                CellAddress::Format(range.end_row, range.end_col);
    return range.start_row == range.end_row && range.start_col == range.end_col;
  });
  std::erase_if(ws.tables, [&](SheetTable& table) {
    auto& r = table.range;
    if (axis == SheetAxis::Row) return !change.Shift(r.start.row, r.end.row);
    if (at >= r.start.col && at <= r.end.col) {
      const auto pos = at - r.start.col;
      if (delta < 0 && pos < table.columns.size()) table.columns.erase(table.columns.begin() + pos);
      if (delta > 0 && pos > 0 && pos <= table.columns.size()) {
        table.columns.insert(table.columns.begin() + pos, "Column" + std::to_string(table.columns.size() + 1));
      }
    }
    return !change.Shift(r.start.col, r.end.col);
  });
  book.RecalculateFormulas();
}

} // namespace huxerui::office::internal
