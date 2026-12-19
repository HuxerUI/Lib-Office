#include "document_actions.h"
#include "demo/documents.h"
#include "../../../src/core/document_save.h"

#include <app_resources.h>

#include <chrono>
#include <filesystem>

namespace clear_office {

using namespace huxerui;
using namespace huxerui::office;

std::string ExtensionFromMimeType(std::string_view mime) {
  const auto semi = mime.find(';');
  if (semi != std::string_view::npos) mime = mime.substr(0, semi);
  while (!mime.empty() && std::isspace(static_cast<unsigned char>(mime.front()))) mime.remove_prefix(1);
  while (!mime.empty() && std::isspace(static_cast<unsigned char>(mime.back()))) mime.remove_suffix(1);
  std::string lower(mime);
  std::ranges::transform(lower, lower.begin(), [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
  if (lower == "application/vnd.openxmlformats-officedocument.wordprocessingml.document") return "docx";
  if (lower == "application/vnd.ms-word.document.macroenabled.12") return "docm";
  if (lower == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet") return "xlsx";
  if (lower == "application/vnd.ms-excel.sheet.macroenabled.12") return "xlsm";
  if (lower == "application/vnd.openxmlformats-officedocument.presentationml.presentation") return "pptx";
  if (lower == "application/vnd.ms-powerpoint.presentation.macroenabled.12") return "pptm";
  if (lower == "text/csv" || lower == "text/comma-separated-values" || lower == "application/csv") return "csv";
  if (lower == "text/tab-separated-values") return "tsv";
  if (lower == "text/markdown" || lower == "text/x-markdown") return "md";
  return {};
}

namespace {

std::string ResolveOfficeExtension(const FileReference& file) {
  const auto ext = clear_office::LowerExtension(file.Name());
  if (std::ranges::find(kOfficeExtensions, ext) != kOfficeExtensions.end()) return ext;
  if (const auto mime = file.ContentType(); mime && !mime->empty()) {
    return ExtensionFromMimeType(*mime);
  }
  return {};
}

StringResource OfficeErrorText(OfficeErrorCode code) {
  switch (code) {
    case OfficeErrorCode::InvalidArgument: return app::strings::error_argument;
    case OfficeErrorCode::FileNotFound: return app::strings::error_missing;
    case OfficeErrorCode::IoError: return app::strings::error_io;
    case OfficeErrorCode::InvalidArchive: return app::strings::error_archive;
    case OfficeErrorCode::UnsupportedCompression: return app::strings::error_compression;
    case OfficeErrorCode::EncryptedDocument: return app::strings::error_encrypted;
    case OfficeErrorCode::LegacyBinaryFormat: return app::strings::error_legacy;
    case OfficeErrorCode::UnsupportedFormat: return app::strings::error_format;
    case OfficeErrorCode::InvalidXml: return app::strings::error_xml;
    case OfficeErrorCode::MissingRequiredPart: return app::strings::error_part;
    case OfficeErrorCode::LimitExceeded: return app::strings::error_limit;
    case OfficeErrorCode::SerializationError: return app::strings::error_serialize;
  }
  return app::strings::error_io;
}

StatusToast PrintFailure(print::PrintErrorCode code) {
  using print::PrintErrorCode;
  const auto failed = app::strings::toast_print_failed;
  switch (code) {
    case PrintErrorCode::Unsupported: return {failed, app::strings::error_print_unsupported};
    case PrintErrorCode::Unavailable: return {app::strings::toast_print_unavailable};
    case PrintErrorCode::Busy: return {failed, app::strings::error_print_busy};
    case PrintErrorCode::InvalidSettings: return {failed, app::strings::error_print_settings};
    case PrintErrorCode::InvalidPageRange: return {failed, app::strings::error_print_range};
    case PrintErrorCode::ReadFailed: return {failed, app::strings::error_print_read};
    case PrintErrorCode::UnsupportedFormat: return {failed, app::strings::error_format};
    case PrintErrorCode::InvalidDocument: return {failed, app::strings::error_print_document};
    case PrintErrorCode::RenderFailed: return {failed, app::strings::error_print_render};
    case PrintErrorCode::Cancelled: return {app::strings::toast_print_cancelled};
    case PrintErrorCode::PlatformFailure: return {failed, app::strings::error_print_system};
  }
  return {failed, app::strings::error_print_system};
}

Task<OfficeResult<OfficeDocument>> ReadDocument(PendingUnlock request, std::string password) {
  ParseOptions options;
  options.open.password = std::move(password);
  if (request.draft) co_return co_await OfficeDocument::OpenAsync(*request.draft, options);
  const auto& file = *request.file;
  const auto ext = ResolveOfficeExtension(file);
  if (ext == "csv" || ext == "tsv") {
    CsvImportOptions csv;
    if (ext == "tsv") csv.delimiter = '\t';
    co_return co_await OfficeDocument::OpenCsvAsync(file, csv);
  }
  if (ext != "md" && ext != "markdown") co_return co_await OfficeDocument::OpenAsync(file, options);
  auto raw = co_await file.ReadBytesAsync();
  if (!raw.Succeeded()) {
    co_return OfficeResult<OfficeDocument>::Failure({OfficeErrorCode::IoError, raw.Error().message, {}, raw.Error()});
  }
  auto stem = request.name;
  if (const auto dot = stem.find_last_of('.'); dot != std::string::npos) stem = stem.substr(0, dot);
  const std::string_view text(reinterpret_cast<const char*>(raw->data()), raw->size());
  co_return OfficeDocument::CreateWordFromMarkdown(text, MarkdownImportOptions{.title = std::move(stem)});
}

void ForgetDraft(State<RecoveryQueue> drafts, const File& file) {
  drafts.Update([&](auto& list) {
    std::erase_if(list, [&](const RecoveryDraft& draft) { return draft.file == file; });
  });
}

Task<void> OpenDocuments(DocumentActions actions, std::optional<PendingUnlock> initial = {}, std::string password = {}) {
  auto& queue = *actions.open_queue;
  std::optional<StatusToast> first_error;
  while (initial || !queue.files.empty()) {
    PendingUnlock request;
    if (initial) {
      request = std::move(*initial);
      initial.reset();
    } else {
      request.file = std::make_shared<FileReference>(std::move(queue.files.front()));
      queue.files.pop_front();
      request.name = request.file->Name();
      if (const auto local = request.file->AsFile(); local && actions.session.ActivateFile(*local)) {
        actions.status_toast = StatusToast{app::strings::toast_opened, request.name};
        continue;
      }
    }
    actions.status_toast = StatusToast{app::strings::toast_opening, request.name};
    try {
      auto loaded = co_await ReadDocument(request, password);
      if (!password.empty() && !actions.pending_unlock->has_value()) break;
      if (!loaded.Succeeded() && loaded.Error().code == OfficeErrorCode::EncryptedDocument) {
        request.wrong_password = !password.empty();
        actions.pending_unlock = std::move(request);
        actions.status_toast = std::optional<StatusToast>{};
        break;
      }
      actions.pending_unlock = std::optional<PendingUnlock>{};
      actions.unlock_pw = TextEditingValue::FromText("");
      if (!loaded.Succeeded()) {
        if (!first_error) first_error = StatusToast{app::strings::toast_open_failed, request.name,
                                                    OfficeErrorText(loaded.Error().code)};
      } else {
        DocumentTab tab{actions.session.NewController(), request.file};
        internal::ControllerAccess::LoadDocument(tab.controller, std::move(loaded.Value()), request.name,
                                                 password, request.draft.has_value());
        tab.files->draft = request.draft;
        actions.session.Add(std::move(tab));
        if (request.draft) ForgetDraft(actions.recovery_drafts, *request.draft);
        actions.status_toast = StatusToast{request.draft ? app::strings::toast_recovered : app::strings::toast_opened,
                                           request.name};
      }
    } catch (const std::exception&) {
      actions.pending_unlock = std::optional<PendingUnlock>{};
      actions.unlock_pw = TextEditingValue::FromText("");
      if (!first_error) first_error = StatusToast{app::strings::toast_open_failed, request.name,
                                                  OfficeErrorText(OfficeErrorCode::IoError)};
    }
    password.clear();
  }
  if (first_error) actions.status_toast = std::move(first_error);
  queue.pending = !queue.files.empty();
  actions.opening = false;
}

Task<void> SaveDocument(DocumentActions actions, DocumentTab tab, bool in_place, CloseTarget close_after) {
  const auto format = tab.controller.Format();
  using internal::ControllerAccess;
  const auto& ctrl = tab.controller;
  if (!actions.session.Find(tab.id) || tab.files->saving) co_return;
  if (!actions.PrepareOutput(ctrl)) co_return;
  std::string name = ctrl.DisplayName();
  try {
    clear_office::SaveGuard guard(*tab.files);
    const auto snapshot = ControllerAccess::BeginSave(ctrl);
    if (!snapshot.document) co_return;
    const WriteOptions options{.password = snapshot.password};
    if (in_place) {
      const auto saved = co_await internal::SaveReferenceAsync(*snapshot.document, *tab.source, options,
          [&actions] { return actions.temporary_directory.value(); });
      if (!saved.Succeeded()) {
        actions.status_toast = StatusToast{app::strings::toast_save_failed, OfficeErrorText(saved.Error().code)};
        co_return;
      }
      if (!ControllerAccess::FinishSave(ctrl, snapshot)) co_return;
    } else {
      if (name.empty()) {
        name = actions.resources->GetString(format == DocumentFormat::Xlsx ? app::strings::untitled_sheet_file
                                    : format == DocumentFormat::Pptx ? app::strings::untitled_slide_file
                                                                     : app::strings::untitled_word_file);
      }
      name = clear_office::SaveName(name, format);
      const auto ext = clear_office::NativeExtension(format, name);
      const auto& directory = actions.temporary_directory;
      if (!directory || !directory->CreateDirectories()) {
        actions.status_toast = StatusToast{app::strings::toast_save_failed, OfficeErrorText(OfficeErrorCode::IoError)};
        co_return;
      }
      internal::TemporaryFile tmp(*directory, ext);
      const auto saved = co_await snapshot.document->SaveAsync(tmp.file, options);
      if (!saved.Succeeded()) {
        actions.status_toast = StatusToast{app::strings::toast_save_failed, OfficeErrorText(saved.Error().code)};
        co_return;
      }
      SaveFileOptions opts{
          .suggested_name = name,
          .filter = FilePickerFilter{.name = actions.resources->GetString(app::strings::filter_office_document),
                                     .extensions = {ext}},
      };
      const auto result = co_await actions.save_file(tmp.file, opts);
      if (!result.saved) {
        actions.status_toast = StatusToast{app::strings::toast_save_incomplete};
        co_return;
      }
      if (!actions.session.FinishSaveAs(tab.id, result, name, snapshot)) co_return;
    }
  } catch (const std::exception&) {
    actions.status_toast = StatusToast{app::strings::toast_save_failed, OfficeErrorText(OfficeErrorCode::IoError)};
    co_return;
  }
  const auto* found = actions.session.Find(tab.id);
  if (!found) co_return;
  name = ctrl.DisplayName();
  actions.session.RecordRecent(tab.id);
  actions.status_toast = StatusToast{app::strings::toast_saved, name};
  // Undo may have returned to the previous save point while the new version was being written.
  actions.ScheduleDraft(*found);
  if (ctrl.IsDirty()) co_return;
  if (close_after == CloseTarget::Tab) actions.session.CloseSaved(tab.id);
  if (close_after == CloseTarget::Window) actions.owner_win.Close();
}

} // namespace

bool IsOfficeFile(const FileReference& file) {
  if (file.Type() != FileType::File) return false;
  return !ResolveOfficeExtension(file).empty();
}

void InstallFileActivation(ApplicationContext& context) {
  auto queue = std::make_shared<OpenQueue>();
  context.Provide(queue);
  auto activate = [queue](const ApplicationActivation& activation) {
    const auto* opened = std::get_if<FileActivation>(&activation);
    if (!opened) return;
    const auto previous_size = queue->files.size();
    for (const auto& file : opened->files) {
      if (IsOfficeFile(file)) queue->Add(file);
    }
    if (queue->files.size() != previous_size && queue->window) queue->window->Activate();
  };
  const auto& startup = UseApplication().StartupActivation();
  if (startup) activate(*startup);
  context.OnActivation(activate);
}

std::string UseStatusText(const std::optional<StatusToast>& toast) {
  if (!toast) return {};
  if (!toast->first) return UseString(toast->label);
  const auto first = UseString(*toast->first);
  if (!toast->second) return UseString(toast->label, first);
  return UseString(toast->label, first, UseString(*toast->second));
}

DocumentActions UseDocumentActions() {
  DocumentSession session(UseOfficeController(), UseState(SessionState{}));
  auto open_queue = UseService<OpenQueue>();
  auto resources = UseService<Resources>();
  auto file_picker = UseService<FilePicker>();
  auto tasks = UseTaskScope();
  auto owner_win = UseWindow();
  std::shared_ptr<print::PrintService> print_service;
  try {
    print_service = UseService<print::PrintService>();
  } catch (const std::logic_error&) {
    // Some hosts do not install a print service.
  }
  auto status_toast = UseState(std::optional<StatusToast>{});
  auto pending_unlock = UseState(std::optional<PendingUnlock>{});
  auto unlock_pw = UseState(TextEditingValue::FromText(""));
  auto opening = UseState(false);
  auto recovery_checked = UseState(false);
  auto recovery_drafts = UseState(clear_office::RecoveryQueue{});
  const auto application = UseApplication();
  std::optional<File> temporary_directory;
  std::optional<File> recovery_directory;
  try {
    temporary_directory = application.Directories().temporary_directory;
    recovery_directory = application.Directories().data_directory.Child("recovery");
  } catch (const std::logic_error&) {
    // Hosts without application storage can still offer legacy drafts.
  }
  if (!recovery_checked) {
    recovery_checked = true;
    std::error_code ec;
    const auto temporary = std::filesystem::temp_directory_path(ec);
    std::optional<File> legacy;
    if (!ec) legacy.emplace(temporary.u8string());
    recovery_drafts = clear_office::FindDrafts(recovery_directory, legacy);
  }
  DocumentActions actions{session, tasks, owner_win, temporary_directory, resources, {}, {}, print_service,
                          open_queue, status_toast, pending_unlock, unlock_pw, opening, recovery_drafts,
                          recovery_directory};
  if (file_picker->CanOpenFiles()) {
    actions.pick_file = [file_picker](FilePickerFilter filter) {
      return file_picker->OpenFileAsync(std::move(filter));
    };
  }
  if (file_picker->CanSaveFiles()) {
    actions.save_file = [file_picker](File file, SaveFileOptions options) {
      return file_picker->SaveFileAsync(std::move(file), std::move(options));
    };
  }
  Lifecycle([open_queue, owner_win] {
    open_queue->window = owner_win;
    return [open_queue] { open_queue->window.reset(); };
  }, owner_win);

  Lifecycle([actions] { actions.OpenNext(); }, static_cast<bool>(open_queue->pending), actions.WaitingForFile());
  return actions;
}

bool DocumentActions::WaitingForFile() const {
  return opening || pending_unlock->has_value();
}

void DocumentActions::OpenNext() const {
  if (WaitingForFile() || open_queue->files.empty()) return;
  opening = true;
  tasks.Launch(OpenDocuments(*this));
}

void DocumentActions::Unlock() const {
  if (opening || !pending_unlock->has_value() || unlock_pw->text.empty()) return;
  opening = true;
  tasks.Launch(OpenDocuments(*this, pending_unlock->value(), unlock_pw->text));
}

void DocumentActions::CancelUnlock() const {
  pending_unlock = std::optional<PendingUnlock>{};
  unlock_pw = TextEditingValue::FromText("");
  status_toast = std::optional<StatusToast>{};
}

void DocumentActions::Restore(const RecoveryDraft& draft) const {
  if (WaitingForFile() || open_queue->pending) return;
  opening = true;
  tasks.Launch(OpenDocuments(*this, PendingUnlock{.name = draft.name, .draft = draft.file}));
}

void DocumentActions::Dismiss(const RecoveryDraft& draft) const {
  if (WaitingForFile()) return;
  if (!OfficeController::ClearRecoveryDraft(draft.file) && draft.file.Exists()) {
    status_toast = StatusToast{app::strings::toast_discard_failed, draft.name};
    return;
  }
  ForgetDraft(recovery_drafts, draft.file);
}

void DocumentActions::ScheduleDraft(const DocumentTab& tab) const {
  if (!tab.controller.IsDirty()) {
    tab.files->DiscardDraft();
    return;
  }
  tab.files->pending.Cancel();
  tab.files->pending = tasks.Launch([tab, recovery_directory = recovery_directory, status_toast = status_toast]() -> Task<void> {
    co_await Delay(std::chrono::milliseconds(2000));
    const auto& ctrl = tab.controller;
    if (!ctrl.IsDirty()) co_return;
    const auto snapshot = internal::ControllerAccess::SnapshotWithCellEdit(ctrl);
    if (!snapshot) co_return;
    if (!tab.files->draft && recovery_directory && recovery_directory->CreateDirectories()) {
      tab.files->draft = clear_office::NewDraft(*recovery_directory, ctrl);
    }
    if (tab.files->draft) {
      WriteOptions options{.password = ctrl.DocumentPassword()};
      auto result = co_await snapshot->SaveAsync(*tab.files->draft, options);
      if (result.Succeeded()) co_return;
    }
    status_toast = StatusToast{app::strings::toast_recovery_failed, ctrl.DisplayName()};
  });
}

void DocumentActions::OpenPicker() const {
  if (!pick_file) {
    status_toast = StatusToast{app::strings::toast_picker_unavailable};
    return;
  }
  tasks.Launch([actions = *this]() -> Task<void> {
    FilePickerFilter filter{
        .name = actions.resources->GetString(app::strings::filter_office_documents),
        .extensions = kOfficeExtensions,
    };
    try {
      auto picked = co_await actions.pick_file(std::move(filter));
      if (picked) actions.open_queue->Add(std::move(*picked));
    } catch (const std::exception&) {
      actions.status_toast = StatusToast{app::strings::toast_picker_unavailable};
    }
  });
}

void DocumentActions::OpenDemosIfIdle() const {
  if (!session.Tabs().empty() || open_queue->pending || WaitingForFile()) return;
  auto add = [&](OfficeDocument document, StringResource name) {
    auto controller = session.NewController();
    controller.Load(std::move(document), resources->GetString(name));
    session.Add({std::move(controller)}, false);
  };
  add(BuildDemoWordDoc(*resources), app::strings::tab_word_file);
  add(BuildDemoWorkbook(*resources), app::strings::tab_sheet_file);
  add(BuildDemoDeck(*resources), app::strings::tab_slide_file);
}

void DocumentActions::Create(DocumentFormat target_fmt) const {
  OfficeController next_ctrl = session.NewController();
  if (target_fmt == DocumentFormat::Xlsx) {
    next_ctrl.Load(OfficeDocument::CreateWorkbook(resources->GetString(app::strings::untitled_sheet_title)),
                   resources->GetString(app::strings::untitled_sheet_file));
  } else if (target_fmt == DocumentFormat::Pptx) {
    next_ctrl.Load(OfficeDocument::CreatePresentation(resources->GetString(app::strings::untitled_slide_title)),
                   resources->GetString(app::strings::untitled_slide_file));
  } else {
    next_ctrl.Load(OfficeDocument::CreateWord(resources->GetString(app::strings::untitled_word_title)),
                   resources->GetString(app::strings::untitled_word_file));
  }
  session.Add({std::move(next_ctrl)});
}

void DocumentActions::RequestClose(TabId id) const {
  if (session.RequestClose(id)) owner_win.Close();
}

void DocumentActions::Save(TabId id, bool save_as, CloseTarget close_after) const {
  const auto* found = session.Find(id);
  if (!found) return;
  const auto& tab = *found;
  if (tab.files->saving) return;
  const auto format = tab.controller.Format();
  const bool in_place = !save_as && tab.source && clear_office::CanSaveInPlace(
      ResolveOfficeExtension(*tab.source), format, tab.source->CanWrite(), tab.LocalSource(), tab.saved_as_format);
  if (!in_place && !save_file) {
    status_toast = StatusToast{app::strings::toast_picker_unavailable};
    return;
  }
  tasks.Launch(SaveDocument(*this, tab, in_place, close_after));
}

std::uint64_t DocumentActions::CellEditRevision(const OfficeController& controller) {
  return internal::ControllerAccess::CellEditRevision(controller);
}

bool DocumentActions::CanCancelCellEdit(const OfficeController& controller) {
  const auto* edit = internal::ControllerAccess::CellEdit(controller);
  return edit && !edit->value.composition;
}

void DocumentActions::CancelCellEdit(const OfficeController& controller) {
  internal::ControllerAccess::CancelCellEdit(controller);
}

bool DocumentActions::CanStepHistory(const OfficeController& controller, bool redo) {
  return internal::ControllerAccess::CanStepHistory(controller, redo);
}

void DocumentActions::StepHistory(const OfficeController& controller, bool redo) {
  internal::ControllerAccess::StepHistory(controller, redo);
}

bool DocumentActions::PrepareOutput(const OfficeController& controller) const {
  if (internal::ControllerAccess::CommitCellEdit(controller)) return true;
  status_toast = StatusToast{app::strings::toast_cell_edit_invalid};
  return false;
}

void DocumentActions::Print(const OfficeController& current) const {
  if (!print_service) {
    status_toast = StatusToast{app::strings::toast_print_unavailable};
    return;
  }
  if (!PrepareOutput(current)) return;
  status_toast = StatusToast{app::strings::toast_printing};
  tasks.Launch([print_service = print_service, owner_win = owner_win, current, status_toast = status_toast]() -> Task<void> {
    try {
      auto result = co_await print_service->ShowDialogAsync(
          owner_win, current.BuildPrintableDocument(), current.DefaultPrintOptions());
      if (!result.Succeeded()) {
        status_toast = PrintFailure(result.Error().code);
      } else if (result->outcome == print::SubmissionOutcome::Cancelled) {
        status_toast = StatusToast{app::strings::toast_print_cancelled};
      } else {
        status_toast = StatusToast{app::strings::toast_printed};
      }
    } catch (const std::exception&) {
      status_toast = PrintFailure(print::PrintErrorCode::PlatformFailure);
    }
  });
}

void DocumentActions::ExportPdf(const OfficeController& current) const {
  if (!save_file) {
    status_toast = StatusToast{app::strings::toast_picker_unavailable};
    return;
  }
  if (!PrepareOutput(current)) return;
  std::string base = current.DisplayName().empty() ? std::string("document") : current.DisplayName();
  if (const std::size_t dot = base.find_last_of('.'); dot != std::string::npos) base = base.substr(0, dot);
  const std::string pdf_name = base + ".pdf";
  tasks.Launch([actions = *this, current, pdf_name]() -> Task<void> {
    try {
      const auto& directory = actions.temporary_directory;
      if (!directory || !directory->CreateDirectories()) {
        actions.status_toast = StatusToast{app::strings::toast_export_failed, OfficeErrorText(OfficeErrorCode::IoError)};
        co_return;
      }
      internal::TemporaryFile temporary(*directory, "pdf");
      const auto& tmp_file = temporary.file;
      auto res = current.ExportPdf(tmp_file);
      if (!res.Succeeded()) {
        actions.status_toast = StatusToast{app::strings::toast_export_failed, OfficeErrorText(res.Error().code)};
        co_return;
      }
      SaveFileOptions opts{
          .suggested_name = pdf_name,
          .filter = FilePickerFilter{.name = actions.resources->GetString(app::strings::filter_pdf_document), .extensions = {"pdf"}},
      };
      const auto result = co_await actions.save_file(tmp_file, opts);
      actions.status_toast = result.saved ? StatusToast{app::strings::toast_saved, clear_office::SavedFileName(result, pdf_name)}
                                  : StatusToast{app::strings::toast_save_incomplete};
    } catch (const std::exception&) {
      actions.status_toast = StatusToast{app::strings::toast_export_failed, OfficeErrorText(OfficeErrorCode::IoError)};
    }
  });
}

} // namespace clear_office
