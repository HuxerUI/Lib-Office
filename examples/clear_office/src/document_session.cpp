#include "document_session.h"

#include <ranges>

namespace clear_office {

using namespace huxerui::office;

const DocumentTab* DocumentSession::Find(TabId id) const {
  const auto& tabs = Tabs();
  const auto it = std::ranges::find(tabs, id, &DocumentTab::id);
  return it == tabs.end() ? nullptr : &*it;
}

std::size_t DocumentSession::ActiveIndex() const {
  const auto& tabs = Tabs();
  const auto it = std::ranges::find(tabs, state_->active, &DocumentTab::id);
  return it == tabs.end() ? 0 : static_cast<std::size_t>(it - tabs.begin());
}

OfficeController DocumentSession::NewController() const {
  auto controller = anchor_.CreateSession();
  if (const auto* current = Find(state_->active)) controller.SetThemeMode(current->controller.ThemeMode());
  return controller;
}

TabId DocumentSession::Add(DocumentTab tab, bool activate) const {
  if (const auto* current = Find(state_->active)) {
    auto recent = current->controller.RecentDocuments();
    for (const auto& item : std::views::reverse(recent)) {
      tab.controller.RecordRecentDocument(item.title, item.path, item.format);
    }
  }
  const TabId id = state_->next;
  state_.Update([&](SessionState& s) {
    tab.id = s.next++;
    if (activate || s.tabs.empty()) s.active = id;
    s.tabs.push_back(std::move(tab));
  });
  RecordRecent(id);
  return id;
}

void DocumentSession::Activate(TabId id) const {
  if (id == state_->active || !Find(id)) return;
  SyncRecent();
  state_.Update([&](SessionState& s) { s.active = id; });
}

bool DocumentSession::ActivateFile(const File& file) const {
  for (const auto& tab : Tabs()) {
    if (tab.LocalSource() == file) {
      Activate(tab.id);
      return true;
    }
  }
  return false;
}

void DocumentSession::SyncRecent() const {
  const auto* active = Find(state_->active);
  if (!active) return;
  const auto recent = active->controller.RecentDocuments();
  for (const auto& tab : Tabs()) {
    if (tab.id == active->id || tab.controller.RecentDocuments() == recent) continue;
    tab.controller.ClearRecentDocuments();
    for (const auto& item : std::views::reverse(recent)) {
      tab.controller.RecordRecentDocument(item.title, item.path, item.format);
    }
  }
}

void DocumentSession::RecordRecent(TabId id) const {
  const auto* tab = Find(id);
  if (!tab || !tab->source) return;
  const auto local = tab->LocalSource();
  const auto name = tab->controller.DisplayName();
  const auto path = local ? local->Path() : name;
  for (const auto& item : Tabs()) item.controller.RecordRecentDocument(name, path, tab->controller.Format());
}

bool DocumentSession::FinishSaveAs(TabId id, const huxerui::SaveFileResult& result, const std::string& name,
                                   const internal::SaveSnapshot& snapshot) const {
  bool applied = false;
  state_.Update([&](SessionState& s) {
    const auto it = std::ranges::find(s.tabs, id, &DocumentTab::id);
    if (it != s.tabs.end()) applied = it->FinishSaveAs(result, name, snapshot);
  });
  return applied;
}

void DocumentSession::CancelClose() const {
  state_.Update([](SessionState& s) { s.closing = {}; });
}

bool DocumentSession::RequestClose(TabId id) const {
  const auto* tab = Find(id);
  if (!tab || tab->files->saving || Closing().target != CloseTarget::None) return false;
  if (Tabs().size() == 1) return true;
  if (tab->controller.IsDirty()) {
    state_.Update([&](SessionState& s) { s.closing = {id, CloseTarget::Tab}; });
  } else {
    Remove(id);
  }
  return false;
}

bool DocumentSession::InterceptWindowClose() const {
  if (state_->discard_last) {
    state_.Update([](SessionState& s) { s.discard_last = false; });
    return false;
  }
  const auto& tabs = Tabs();
  if (Closing().target != CloseTarget::None ||
      std::ranges::any_of(tabs, [](const auto& tab) { return tab.files->saving; })) return true;
  const auto start = ActiveIndex();
  for (std::size_t offset = 0; offset < tabs.size(); ++offset) {
    const auto& tab = tabs[(start + offset) % tabs.size()];
    if (!tab.controller.IsDirty()) continue;
    const auto id = tab.id;
    Activate(id);
    state_.Update([&](SessionState& s) { s.closing = {id, CloseTarget::Window}; });
    return true;
  }
  return false;
}

void DocumentSession::Remove(TabId id) const {
  const auto* tab = Find(id);
  if (!tab || tab->files->saving || Tabs().size() <= 1) return;
  SyncRecent();
  tab->files->DiscardDraft();
  state_.Update([&](SessionState& s) {
    const auto it = std::ranges::find(s.tabs, id, &DocumentTab::id);
    if (s.active == id) s.active = (it == s.tabs.begin() ? it + 1 : it - 1)->id;
    s.tabs.erase(it);
  });
}

bool DocumentSession::DiscardChanges() const {
  const auto request = Closing();
  CancelClose();
  const auto* tab = Find(request.id);
  if (!tab || tab->files->saving) return false;
  if (Tabs().size() == 1 && request.target == CloseTarget::Window) {
    tab->files->DiscardDraft();
    state_.Update([](SessionState& s) { s.discard_last = true; });
  } else {
    Remove(request.id);
  }
  return request.target == CloseTarget::Window;
}

void DocumentSession::CloseSaved(TabId id) const {
  const auto* tab = Find(id);
  if (tab && !tab->controller.IsDirty()) Remove(id);
}

} // namespace clear_office
