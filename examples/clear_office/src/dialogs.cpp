#include "shell.h"

#include <app_resources.h>

namespace clear_office {

using namespace huxerui;
using namespace huxerui::office;

namespace {

enum class DialogButtonStyle { Cancel, Discard, Primary };

View DialogButton(const ShellPalette& pal, StringResource label, DialogButtonStyle style, std::function<void()> on_click) {
  const bool primary = style == DialogButtonStyle::Primary;
  const auto ink = primary ? Color::White() : style == DialogButtonStyle::Discard ? pal.danger : pal.ink_secondary;
  const auto fill = primary ? pal.accent_fill : style == DialogButtonStyle::Discard ? pal.surface : pal.chrome_bg;
  View button = Row {
    Text(label)
        .LineLimit(1)
        .Overflow(TextOverflow::Ellipsis)
        .Style(TextStyle{Font::System(12.0F).WithWeight(primary ? FontWeight::SemiBold : FontWeight::Regular), ink}),
  }.With(Padding(EdgeInsets::Symmetric(primary ? 16.0F : 12.0F, 6.0F)), Background(fill),
         CornerRadius(5.0F), PointerCursor(PointerCursorKind::Hand))
      .OnClick(std::move(on_click));
  if (!primary) button = std::move(button).With(Border(pal.border, 1.0F));
  return button;
}

View Dialog(View content, const ShellPalette& pal, std::string key, StringResource title,
            std::string description, Views fields, Views buttons, std::function<void()> cancel) {
  View card = ScrollView(
      Column {
        Text(title).Style(TextStyle{Font::System(14.5F).WithWeight(FontWeight::SemiBold), pal.ink}),
        Text(std::move(description)).Style(TextStyle{Font::System(12.0F), pal.ink_secondary}),
        std::move(fields),
        Row { Spacer(), std::move(buttons) }.With(Spacing(8.0F), CrossAlign(CrossAxisAlignment::Center)),
      }.With(
          Spacing(12.0F),
          Padding(20.0F),
          CrossAlign(CrossAxisAlignment::Stretch)))
      .ScrollAxis(Axis::Vertical)
      .Key(std::move(key))
      .With(
          Frame{.width = 410.0F},
          Background(pal.surface),
          Border(pal.border, 1.0F),
          CornerRadius(10.0F),
          ClipChildren(),
          ScrollBar(),
          Shadow{.color = Color::Rgb(15, 23, 42, 0.28F), .blur_radius = 24.0F},
          ViewMotion{AnimateTo(1.0F, TweenSpec{.duration = 0.18, .easing = Easing::EaseOut})}
              .Opacity(0.0F, 1.0F)
              .Scale(0.94F, 1.0F))
      .On<ViewEvents::Pointer>([](const PointerEvent&) {})
      .On<ViewEvents::ScrollInput>([](const ScrollInputEvent&) { return true; })
      .On<ViewEvents::ContextMenuRequested>([](Point) {});
  View scrim = Column { std::move(card) }
                   .Key("clear.dialog.scrim")
                   .With(Padding(12.0F),
                         MainAlign(MainAxisAlignment::Center),
                         CrossAlign(CrossAxisAlignment::Center),
                         Background(Color::Rgb(15, 23, 42, 0.45F)))
                   .On<ViewEvents::Pointer>([](const PointerEvent&) {})
                   .On<ViewEvents::ScrollInput>([](const ScrollInputEvent&) { return true; })
                   .On<ViewEvents::ContextMenuRequested>([](Point) {});
  return Stack {
    std::move(content),
    std::move(scrim),
  }.With(Grow(), Align(HorizontalAlignment::Stretch, VerticalAlignment::Stretch))
      .On<ViewEvents::BackRequested>(std::move(cancel));
}

} // namespace

[[huxerui::composable]]
View WithDocumentDialogs(View content, DocumentActions actions, ShellPalette pal) {
  const auto session = actions.session;
  const auto request = session.Closing();
  if (const auto* target = session.Find(request.id)) {
    const auto description = UseString(app::strings::dlg_unsaved_desc, target->controller.DisplayName());
    auto cancel = [session] { session.CancelClose(); };
    Views buttons;
    buttons.Add(DialogButton(pal, app::strings::dlg_unlock_cancel, DialogButtonStyle::Cancel, cancel));
    buttons.Add(DialogButton(pal, app::strings::dlg_unsaved_discard, DialogButtonStyle::Discard, [actions] {
      if (actions.session.DiscardChanges()) actions.owner_win.Close();
    }));
    buttons.Add(DialogButton(pal, app::strings::dlg_unsaved_save, DialogButtonStyle::Primary, [actions, request] {
      actions.session.CancelClose();
      actions.Save(request.id, false, request.target);
    }));
    return Dialog(std::move(content), pal, "clear.dialog.unsaved", app::strings::dlg_unsaved_title,
                  description, {}, std::move(buttons), cancel);
  }

  const std::optional<PendingUnlock> unlock = actions.pending_unlock;
  if (!unlock) return content;
  const auto password = actions.unlock_pw;
  auto submit = [actions] { actions.Unlock(); };
  auto cancel = [actions] { actions.CancelUnlock(); };
  Views fields;
  fields.Add(TextField(password)
                 .Secure(true)
                 .Placeholder(UseString(app::strings::dlg_unlock_placeholder))
                 .OnChanged([password](const TextEditingValue& value) { password = value; })
                 .OnSubmitted(submit));
  if (unlock->wrong_password) {
    fields.Add(Text(app::strings::dlg_unlock_wrong).Style(TextStyle{Font::System(11.5F), pal.danger}));
  }
  Views buttons;
  buttons.Add(DialogButton(pal, app::strings::dlg_unlock_cancel, DialogButtonStyle::Cancel, cancel));
  buttons.Add(DialogButton(pal, app::strings::dlg_unlock_btn, DialogButtonStyle::Primary, submit));
  return Dialog(std::move(content), pal, "clear.dialog.unlock", app::strings::dlg_unlock_title,
                UseString(app::strings::dlg_unlock_desc, unlock->name), std::move(fields), std::move(buttons), cancel);
}

} // namespace clear_office
