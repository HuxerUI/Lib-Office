#pragma once

#include <huxerui/office.h>

#include <algorithm>
#include <cctype>
#include <optional>
#include <string>

namespace clear_office {

using huxerui::File;
using huxerui::office::DocumentFormat;

inline std::string NativeExtension(DocumentFormat format, std::string_view name = {}) {
  std::string ext = format == DocumentFormat::Xlsx ? "xlsx" : format == DocumentFormat::Pptx ? "pptx" : "docx";
  if (name.size() >= 5 && name[name.size() - 5] == '.') {
    std::string suffix(name.substr(name.size() - 4));
    std::ranges::transform(suffix, suffix.begin(), [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
    if (suffix.back() == 'm' && suffix.compare(0, 3, ext, 0, 3) == 0) return suffix;
  }
  return ext;
}

inline std::optional<File> InPlaceTarget(const std::optional<File>& source, DocumentFormat format) {
  if (!source) return std::nullopt;
  std::string name = source->Name();
  std::ranges::transform(name, name.begin(), [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
  if (!name.ends_with("." + NativeExtension(format, name))) return std::nullopt;
  return source;
}

inline std::string SaveName(std::string name, DocumentFormat format) {
  if (const auto slash = name.find_last_of("/\\"); slash != std::string::npos) name.erase(0, slash + 1);
  const auto ext = NativeExtension(format, name);
  if (const auto dot = name.rfind('.'); dot != std::string::npos) name.resize(dot);
  if (name.empty() || name == "." || name == "..") name = "document";
  return name + "." + ext;
}

} // namespace clear_office
