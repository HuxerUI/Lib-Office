#pragma once

#include <huxerui/office.h>

#include "../../../src/internal/controller_access.h"
#include "../../../src/internal/temporary_file.h"

#include <algorithm>
#include <cctype>
#include <deque>
#include <memory>
#include <optional>
#include <string>

namespace clear_office {

using huxerui::File;
using huxerui::office::DocumentFormat;
using huxerui::office::OfficeController;

struct TabFiles {
  bool saving = false;
  huxerui::TaskHandle pending;
  std::optional<File> draft;

  void DiscardDraft() {
    pending.Cancel();
    if (draft && OfficeController::ClearRecoveryDraft(*draft)) draft.reset();
  }
};

struct DocumentTab {
  OfficeController controller;
  std::optional<File> source;
  std::shared_ptr<TabFiles> files = std::make_shared<TabFiles>();

  bool operator==(const DocumentTab&) const = default;
};

struct SaveGuard {
  explicit SaveGuard(TabFiles& state) : files(state) { files.saving = true; }
  ~SaveGuard() { files.saving = false; }

  TabFiles& files;
};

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

struct RecoveryDraft {
  File file;
  std::string name;

  bool operator==(const RecoveryDraft&) const = default;
};

using RecoveryQueue = std::deque<RecoveryDraft>;

inline File NewDraft(const File& directory, const OfficeController& ctrl) {
  auto name = SaveName(ctrl.DisplayName(), ctrl.Format());
  for (auto& c : name) {
    if (std::string_view("<>:\"|?*").find(c) != std::string_view::npos ||
        static_cast<unsigned char>(c) < 32) c = '_';
  }
  if (name.size() > 120) name = "document." + NativeExtension(ctrl.Format(), name);
  return directory.Child("draft-" + huxerui::office::internal::UniqueFileId() + "_" + name);
}

inline RecoveryQueue FindDrafts(const std::optional<File>& directory, const std::optional<File>& legacy_directory) {
  RecoveryQueue result;
  if (directory) {
    const auto children = directory->ListChildren();
    if (children.Succeeded()) {
      for (const auto& file : children.Value()) {
        const auto name = file.Name();
        const auto separator = name.find('_');
        if (!name.starts_with("draft-") || separator == std::string::npos || separator + 1 == name.size()) continue;
        const auto ext = file.Extension();
        if (ext != ".docx" && ext != ".docm" && ext != ".xlsx" && ext != ".xlsm" &&
            ext != ".pptx" && ext != ".pptm") continue;
        if (OfficeController::HasRecoveryDraft(file)) result.push_back({file, name.substr(separator + 1)});
      }
      std::ranges::sort(result, std::greater{}, [](const RecoveryDraft& draft) { return draft.file.Name(); });
    }
  }
  if (legacy_directory) {
    for (const auto* ext : {".docx", ".xlsx", ".pptx"}) {
      const auto file = legacy_directory->Child(std::string("clear_office_recovery") + ext);
      if (OfficeController::HasRecoveryDraft(file)) result.push_back({file, std::string("Recovered") + ext});
    }
  }
  return result;
}

} // namespace clear_office
