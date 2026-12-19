#pragma once

#include "document_files.h"

#include <huxerui/state.h>

namespace clear_office {

using DocumentTabs = std::vector<DocumentTab>;

enum class CloseTarget { None, Tab, Window };

struct PendingClose {
  TabId id = 0;
  CloseTarget target = CloseTarget::None;

  bool operator==(const PendingClose&) const = default;
};

struct SessionState {
  DocumentTabs tabs;
  TabId active = 0;
  TabId next = 1;
  PendingClose closing;
  bool discard_last = false;

  bool operator==(const SessionState&) const = default;
};

class DocumentSession {
public:
  DocumentSession(OfficeController anchor, huxerui::State<SessionState> state)
      : anchor_(std::move(anchor)), state_(std::move(state)) {}

  const DocumentTabs& Tabs() const { return state_->tabs; }

  const DocumentTab* Find(TabId id) const;

  std::size_t ActiveIndex() const;

  OfficeController NewController() const;

  TabId Add(DocumentTab tab, bool activate = true) const;

  void Activate(TabId id) const;

  bool ActivateFile(const File& file) const;

  void SyncRecent() const;

  void RecordRecent(TabId id) const;

  bool FinishSaveAs(TabId id, const huxerui::SaveFileResult& result, const std::string& name,
                    const huxerui::office::internal::SaveSnapshot& snapshot) const;

  PendingClose Closing() const { return state_->closing; }

  void CancelClose() const;

  bool RequestClose(TabId id) const;

  bool InterceptWindowClose() const;

  bool DiscardChanges() const;

  void CloseSaved(TabId id) const;

private:
  void Remove(TabId id) const;

  OfficeController anchor_;
  huxerui::State<SessionState> state_;
};

} // namespace clear_office
