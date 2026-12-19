#pragma once

#include "controller/controller_access.h"

namespace huxerui::office::internal {

enum class TextToggle { Bold, Italic, Underline, Strike };

class TextFormatActions {
public:
  explicit TextFormatActions(OfficeController controller) : ctrl(std::move(controller)) {}

  OfficeRun ActiveRun() const;

  bool CanFormat() const;

  void Toggle(TextToggle toggle) const;

  void AdjustFontSize(double delta) const;

  void SetFontSize(double pt) const;

  void SetFontFamily(std::string family) const;

  void SetColor(std::string rgb) const;

  void SetAlign(ParagraphAlign align) const;

private:
  OfficeController ctrl;
};

} // namespace huxerui::office::internal
