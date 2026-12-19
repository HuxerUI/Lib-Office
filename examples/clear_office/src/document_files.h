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
#include <type_traits>
#include <utility>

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

struct PickerSave {
  bool saved;
  std::shared_ptr<const huxerui::FileReference> destination;

  std::string NameOr(const std::string& fallback) const {
    if (destination) {
      if (auto name = destination->Name(); !name.empty()) return name;
      if (const auto file = destination->AsFile()) return file->Name();
    }
    return fallback;
  }
};

template <class Result>
PickerSave PickerOutcome(Result result) {
  if constexpr (std::is_same_v<Result, bool>) {
    // The packaged 0.8.0 SDK reports only whether the export succeeded.
    return {result, {}};
  } else {
    if (!result.saved || !result.destination) return {result.saved, {}};
    return {true, std::make_shared<huxerui::FileReference>(std::move(*result.destination))};
  }
}

struct DocumentTab {
  OfficeController controller;
  std::shared_ptr<const huxerui::FileReference> source;
  std::shared_ptr<TabFiles> files = std::make_shared<TabFiles>();
  DocumentFormat saved_as_format = DocumentFormat::Unknown;

  std::optional<File> LocalSource() const {
    return source ? source->AsFile() : std::nullopt;
  }

  void FinishSaveAs(const PickerSave& result, const std::string& suggested_name,
                    const std::shared_ptr<const huxerui::office::OfficeDocument>& snapshot,
                    std::string_view password) {
    if (!result.saved || !snapshot) return;
    source = result.destination;
    saved_as_format = source ? snapshot->Format() : DocumentFormat::Unknown;
    huxerui::office::internal::ControllerAccess::MarkSaved(controller, snapshot, password, result.NameOr(suggested_name));
  }

  bool operator==(const DocumentTab&) const = default;
};

struct SaveGuard {
  explicit SaveGuard(TabFiles& state) : files(state) { files.saving = true; }
  ~SaveGuard() { files.saving = false; }

  TabFiles& files;
};

inline std::string LowerExtension(std::string_view name) {
  const auto dot = name.rfind('.');
  if (dot == std::string_view::npos) return {};
  std::string ext(name.substr(dot + 1));
  std::ranges::transform(ext, ext.begin(), [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
  return ext;
}

inline bool MatchesFormat(std::string_view extension, DocumentFormat format) {
  switch (format) {
    case DocumentFormat::Docx: return extension == "docx" || extension == "docm";
    case DocumentFormat::Xlsx: return extension == "xlsx" || extension == "xlsm";
    case DocumentFormat::Pptx: return extension == "pptx" || extension == "pptm";
    default: return false;
  }
}

inline std::string NativeExtension(DocumentFormat format, std::string_view name = {}) {
  const auto ext = LowerExtension(name);
  if (MatchesFormat(ext, format)) return ext;
  return format == DocumentFormat::Xlsx ? "xlsx" : format == DocumentFormat::Pptx ? "pptx" : "docx";
}

inline bool CanSaveInPlace(std::string_view resolved_extension, DocumentFormat format, bool writable,
                           const std::optional<File>& local = std::nullopt,
                           DocumentFormat saved_as_format = DocumentFormat::Unknown) {
  if (!writable || format == DocumentFormat::Unknown) return false;
  // A picker can return a name without an extension. We know the format written by Save As.
  if (saved_as_format != DocumentFormat::Unknown) return saved_as_format == format;
  if (!MatchesFormat(resolved_extension, format)) return false;
  return !local || MatchesFormat(LowerExtension(local->Name()), format);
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
