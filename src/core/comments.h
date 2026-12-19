#pragma once

#include <huxerui/office/spreadsheet/model.h>

#include <charconv>
#include <optional>
#include <string_view>
#include <utility>
#include <unordered_set>

namespace huxerui::office::internal {

inline std::optional<std::size_t> WordCommentBlock(std::string_view anchor) {
  constexpr std::string_view prefix = "docx:block=";
  if (!anchor.starts_with(prefix)) return std::nullopt;
  anchor.remove_prefix(prefix.size());
  std::size_t block = 0;
  const auto end = anchor.data() + anchor.size();
  const auto result = std::from_chars(anchor.data(), end, block);
  if (result.ec != std::errc{} || result.ptr != end || block == 0) return std::nullopt;
  return block - 1;
}

inline std::optional<CellPosition> SheetCommentPosition(std::string_view anchor) {
  const auto bang = anchor.rfind('!');
  if (bang != std::string_view::npos) anchor.remove_prefix(bang + 1);
  return CellAddress::Parse(anchor);
}

// Structured comments may reference blank cells that have no entry in Worksheet::rows.
template <typename Transform>
void RemapSheetComments(Worksheet& sheet, Transform transform) {
  auto dest = sheet.comments.begin();
  for (auto it = sheet.comments.begin(); it != sheet.comments.end(); ++it) {
    if (const auto pos = SheetCommentPosition(it->anchor)) {
      const std::optional<CellPosition> next = transform(*pos);
      if (!next) continue;
      const auto prefix = it->anchor.find('!') != std::string::npos ? sheet.name + "!" : std::string{};
      it->anchor = prefix + CellAddress::Format(next->row, next->col);
    }
    if (dest != it) *dest = std::move(*it);
    ++dest;
  }
  sheet.comments.erase(dest, sheet.comments.end());
}

inline void ShiftSheetComments(Worksheet& sheet, std::uint32_t CellPosition::*axis,
                               std::uint32_t target, int delta) {
  RemapSheetComments(sheet, [&](CellPosition pos) -> std::optional<CellPosition> {
    auto& index = pos.*axis;
    if (delta < 0 && index == target) return std::nullopt;
    if (index >= target) index = delta > 0 ? index + 1 : index - 1;
    return pos;
  });
}

// Worksheet comments take precedence over the text mirrored on individual cells.
template <typename Sheet, typename Visitor>
void VisitSheetComments(Sheet& sheet, Visitor visit) {
  auto key = [](CellPosition pos) { return (static_cast<std::uint64_t>(pos.row) << 32) | pos.col; };
  std::unordered_set<std::uint64_t> anchors;
  for (std::size_t i = 0; i < sheet.comments.size(); ++i) {
    auto& comment = sheet.comments[i];
    const auto pos = SheetCommentPosition(comment.anchor);
    if (pos) anchors.insert(key(*pos));
    if (!visit(std::optional{i}, pos.value_or(CellPosition{0, 0}), comment.text)) return;
  }
  for (auto& row : sheet.rows) {
    for (auto& cell : row.cells) {
      if (cell.comment.empty()) continue;
      const CellPosition pos{row.row_index, cell.col};
      if (!anchors.contains(key(pos)) && !visit(std::nullopt, pos, cell.comment)) return;
    }
  }
}

} // namespace huxerui::office::internal
