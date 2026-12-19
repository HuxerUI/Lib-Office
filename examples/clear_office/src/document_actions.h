#pragma once

#include "document_session.h"

#include <huxerui/huxerui.h>
#include <huxerui/print.h>

namespace clear_office {

inline const std::vector<std::string> kOfficeExtensions{"docx", "docm", "xlsx", "xlsm", "pptx", "pptm", "csv", "tsv", "md", "markdown"};

struct OpenQueue {
  std::deque<huxerui::FileReference> files;
  huxerui::State<bool> pending{false};
  std::optional<huxerui::WindowHandle> window;

  void Add(huxerui::FileReference file) {
    files.push_back(std::move(file));
    pending = true;
  }
};

struct StatusToast {
  huxerui::StringResource label;
  std::optional<huxerui::StringVariant> first, second;

  bool operator==(const StatusToast&) const = default;
};

struct PendingUnlock {
  std::shared_ptr<const huxerui::FileReference> file;
  std::string name;
  bool wrong_password = false;
  std::optional<File> draft;

  bool operator==(const PendingUnlock&) const = default;
};

struct DocumentActions {
  DocumentSession session;
  huxerui::TaskScope tasks;
  huxerui::WindowHandle owner_win;
  std::optional<File> temporary_directory;
  std::shared_ptr<huxerui::Resources> resources;
  std::function<huxerui::Task<std::optional<huxerui::FileReference>>(huxerui::FilePickerFilter)> pick_file;
  std::function<huxerui::Task<huxerui::SaveFileResult>(File, huxerui::SaveFileOptions)> save_file;
  std::shared_ptr<huxerui::print::PrintService> print_service;
  std::shared_ptr<OpenQueue> open_queue;
  huxerui::State<std::optional<StatusToast>> status_toast;
  huxerui::State<std::optional<PendingUnlock>> pending_unlock;
  huxerui::State<huxerui::TextEditingValue> unlock_pw;
  huxerui::State<bool> opening;
  huxerui::State<RecoveryQueue> recovery_drafts;
  std::optional<File> recovery_directory;

  bool WaitingForFile() const;

  void OpenNext() const;

  void OpenPicker() const;

  void Unlock() const;

  void CancelUnlock() const;

  void Restore(const RecoveryDraft& draft) const;

  void Dismiss(const RecoveryDraft& draft) const;

  void ScheduleDraft(const DocumentTab& tab) const;

  void OpenDemosIfIdle() const;
  void Create(DocumentFormat format) const;

  void RequestClose(TabId id) const;

  void Save(TabId id, bool save_as = false, CloseTarget close_after = CloseTarget::None) const;

  static std::uint64_t CellEditRevision(const OfficeController& controller);

  static bool CanCancelCellEdit(const OfficeController& controller);

  static void CancelCellEdit(const OfficeController& controller);

  static bool CanStepHistory(const OfficeController& controller, bool redo);

  static void StepHistory(const OfficeController& controller, bool redo);

  bool PrepareOutput(const OfficeController& controller) const;

  void Print(const OfficeController& controller) const;

  void ExportPdf(const OfficeController& controller) const;
};

void InstallFileActivation(huxerui::ApplicationContext& context);

std::string ExtensionFromMimeType(std::string_view mime);

bool IsOfficeFile(const huxerui::FileReference& file);

DocumentActions UseDocumentActions();

std::string UseStatusText(const std::optional<StatusToast>& toast);

} // namespace clear_office
