#pragma once

#include "internal/opc.h"

#include <huxerui/office/model.h>

#include <unordered_map>

namespace huxerui::office::internal {

struct CommentMessage {
  OfficeComment comment;
  std::string key;
  std::string parent;
};

// Word uses paragraph IDs, Excel uses comment IDs. A reply can precede its parent in the part.
inline std::vector<OfficeComment> GroupCommentMessages(std::vector<CommentMessage> messages) {
  std::unordered_map<std::string, std::size_t> by_id;
  for (std::size_t i = 0; i < messages.size(); ++i) {
    if (!messages[i].key.empty()) by_id.emplace(messages[i].key, i);
  }
  const auto unknown = messages.size();
  std::vector<std::size_t> roots(messages.size(), unknown);
  std::vector<std::size_t> path;
  for (std::size_t i = 0; i < messages.size(); ++i) {
    if (roots[i] != unknown) continue;
    path.clear();
    auto index = i;
    while (roots[index] == unknown) {
      roots[index] = index;
      path.push_back(index);
      auto it = by_id.find(messages[index].parent);
      if (it == by_id.end()) break;
      index = it->second;
    }
    for (auto item : path) roots[item] = roots[index];
  }
  for (std::size_t i = 0; i < messages.size(); ++i) {
    if (roots[i] == i) continue;
    auto& root = messages[roots[i]].comment;
    auto& reply = messages[i].comment;
    if (!reply.author.empty() && reply.author != root.author) reply.text.insert(0, reply.author + ": ");
    root.replies.push_back(std::move(reply.text));
  }
  std::vector<OfficeComment> result;
  for (std::size_t i = 0; i < messages.size(); ++i) {
    if (roots[i] == i) result.push_back(std::move(messages[i].comment));
  }
  return result;
}

inline void ReadCommentAuthors(const PackageImpl& pkg, const std::string& path, std::string_view attribute,
                               std::unordered_map<std::string, std::string>& authors) {
  auto xml = pkg.ReadXmlPart(path);
  if (!xml.Succeeded()) return;
  for (auto author : xml.Value().document_element().children()) {
    const auto id = AttrLocal(author, "id");
    const auto name = AttrLocal(author, attribute);
    if (id && name) authors[std::string(*id)] = *name;
  }
}

} // namespace huxerui::office::internal
