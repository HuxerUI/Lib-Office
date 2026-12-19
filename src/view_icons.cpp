#include "internal/view_chrome.h"

#include <huxerui/huxerui.h>
#include <algorithm>
#include <array>
#include <cmath>

namespace huxerui::office::internal {

View OfficeIcon(IconKind kind, Color color, float size) {
  return Canvas([kind, color](PaintContext& p, Size s) {
    const float w = s.width;
    const float h = s.height;
    const StrokeStyle st{.width = 1.45F, .cap = StrokeCap::Round, .join = StrokeJoin::Round};
    const StrokeStyle thin{.width = 1.15F, .cap = StrokeCap::Round, .join = StrokeJoin::Round};
    switch (kind) {
      case IconKind::Undo:
        p.DrawLine({w * 0.22F, h * 0.42F}, {w * 0.66F, h * 0.42F}, color, st);
        p.DrawLine({w * 0.22F, h * 0.42F}, {w * 0.38F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.22F, h * 0.42F}, {w * 0.38F, h * 0.60F}, color, st);
        p.DrawLine({w * 0.66F, h * 0.42F}, {w * 0.78F, h * 0.56F}, color, st);
        p.DrawLine({w * 0.78F, h * 0.56F}, {w * 0.66F, h * 0.74F}, color, st);
        p.DrawLine({w * 0.42F, h * 0.74F}, {w * 0.66F, h * 0.74F}, color, st);
        break;
      case IconKind::Redo:
        p.DrawLine({w * 0.78F, h * 0.42F}, {w * 0.34F, h * 0.42F}, color, st);
        p.DrawLine({w * 0.78F, h * 0.42F}, {w * 0.62F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.78F, h * 0.42F}, {w * 0.62F, h * 0.60F}, color, st);
        p.DrawLine({w * 0.34F, h * 0.42F}, {w * 0.22F, h * 0.56F}, color, st);
        p.DrawLine({w * 0.22F, h * 0.56F}, {w * 0.34F, h * 0.74F}, color, st);
        p.DrawLine({w * 0.34F, h * 0.74F}, {w * 0.58F, h * 0.74F}, color, st);
        break;
      case IconKind::Cut:
        p.DrawBorder({w * 0.16F, h * 0.60F, w * 0.24F, h * 0.24F}, color, st, CornerRadii{w * 0.12F});
        p.DrawBorder({w * 0.60F, h * 0.60F, w * 0.24F, h * 0.24F}, color, st, CornerRadii{w * 0.12F});
        p.DrawLine({w * 0.34F, h * 0.62F}, {w * 0.72F, h * 0.20F}, color, st);
        p.DrawLine({w * 0.66F, h * 0.62F}, {w * 0.28F, h * 0.20F}, color, st);
        break;
      case IconKind::Copy:
        p.DrawBorder({w * 0.34F, h * 0.30F, w * 0.48F, h * 0.54F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.20F, h * 0.16F}, {w * 0.62F, h * 0.16F}, color, thin);
        p.DrawLine({w * 0.20F, h * 0.16F}, {w * 0.20F, h * 0.66F}, color, thin);
        break;
      case IconKind::Printer:
        p.DrawBorder({w * 0.28F, h * 0.14F, w * 0.44F, h * 0.24F}, color, thin, CornerRadii{1.0F});
        p.DrawBorder({w * 0.14F, h * 0.36F, w * 0.72F, h * 0.30F}, color, st, CornerRadii{2.0F});
        p.DrawBorder({w * 0.28F, h * 0.56F, w * 0.44F, h * 0.30F}, color, st, CornerRadii{1.0F});
        p.DrawLine({w * 0.36F, h * 0.68F}, {w * 0.64F, h * 0.68F}, color, thin);
        break;
      case IconKind::Paste:
        p.DrawBorder({w * 0.22F, h * 0.24F, w * 0.56F, h * 0.62F}, color, st, CornerRadii{1.5F});
        p.DrawBorder({w * 0.36F, h * 0.14F, w * 0.28F, h * 0.16F}, color, thin, CornerRadii{1.0F});
        break;
      case IconKind::Brush:
        p.DrawBorder({w * 0.24F, h * 0.16F, w * 0.52F, h * 0.32F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.50F, h * 0.48F}, {w * 0.50F, h * 0.86F}, color, st);
        p.DrawLine({w * 0.36F, h * 0.48F}, {w * 0.64F, h * 0.48F}, color, st);
        break;
      case IconKind::Highlighter:
        p.DrawLine({w * 0.26F, h * 0.74F}, {w * 0.64F, h * 0.22F}, color, st);
        p.DrawLine({w * 0.42F, h * 0.78F}, {w * 0.80F, h * 0.26F}, color, st);
        p.DrawLine({w * 0.64F, h * 0.22F}, {w * 0.80F, h * 0.26F}, color, st);
        p.DrawLine({w * 0.20F, h * 0.82F}, {w * 0.42F, h * 0.78F}, color, st);
        break;
      case IconKind::FillBucket:
        p.DrawLine({w * 0.20F, h * 0.50F}, {w * 0.50F, h * 0.20F}, color, st);
        p.DrawLine({w * 0.50F, h * 0.20F}, {w * 0.78F, h * 0.48F}, color, st);
        p.DrawLine({w * 0.78F, h * 0.48F}, {w * 0.48F, h * 0.78F}, color, st);
        p.DrawLine({w * 0.48F, h * 0.78F}, {w * 0.20F, h * 0.50F}, color, st);
        p.DrawCircle({w * 0.82F, h * 0.72F}, 1.8F, color);
        break;
      case IconKind::LineSpacing:
        p.DrawLine({w * 0.22F, h * 0.22F}, {w * 0.22F, h * 0.78F}, color, thin);
        p.DrawLine({w * 0.14F, h * 0.32F}, {w * 0.22F, h * 0.22F}, color, thin);
        p.DrawLine({w * 0.30F, h * 0.32F}, {w * 0.22F, h * 0.22F}, color, thin);
        p.DrawLine({w * 0.14F, h * 0.68F}, {w * 0.22F, h * 0.78F}, color, thin);
        p.DrawLine({w * 0.30F, h * 0.68F}, {w * 0.22F, h * 0.78F}, color, thin);
        p.DrawLine({w * 0.44F, h * 0.28F}, {w * 0.86F, h * 0.28F}, color, st);
        p.DrawLine({w * 0.44F, h * 0.50F}, {w * 0.86F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.44F, h * 0.72F}, {w * 0.86F, h * 0.72F}, color, st);
        break;
      case IconKind::TextCase:
        p.DrawLine({w * 0.14F, h * 0.76F}, {w * 0.32F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.32F, h * 0.24F}, {w * 0.50F, h * 0.76F}, color, st);
        p.DrawLine({w * 0.20F, h * 0.58F}, {w * 0.44F, h * 0.58F}, color, thin);
        p.DrawBorder({w * 0.58F, h * 0.46F, w * 0.26F, h * 0.30F}, color, st, CornerRadii{4.0F});
        p.DrawLine({w * 0.84F, h * 0.46F}, {w * 0.84F, h * 0.76F}, color, st);
        break;
      case IconKind::WrapText:
        p.DrawLine({w * 0.14F, h * 0.26F}, {w * 0.86F, h * 0.26F}, color, st);
        p.DrawLine({w * 0.14F, h * 0.50F}, {w * 0.76F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.76F, h * 0.50F}, {w * 0.76F, h * 0.72F}, color, st);
        p.DrawLine({w * 0.76F, h * 0.72F}, {w * 0.52F, h * 0.72F}, color, st);
        p.DrawLine({w * 0.60F, h * 0.62F}, {w * 0.52F, h * 0.72F}, color, st);
        p.DrawLine({w * 0.60F, h * 0.82F}, {w * 0.52F, h * 0.72F}, color, st);
        p.DrawLine({w * 0.14F, h * 0.72F}, {w * 0.38F, h * 0.72F}, color, st);
        break;
      case IconKind::Borders:
        p.DrawBorder({w * 0.16F, h * 0.16F, w * 0.68F, h * 0.68F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.50F, h * 0.16F}, {w * 0.50F, h * 0.84F}, color, thin);
        p.DrawLine({w * 0.16F, h * 0.50F}, {w * 0.84F, h * 0.50F}, color, thin);
        break;
      case IconKind::CellStyles:
        p.DrawRect({w * 0.14F, h * 0.16F, w * 0.72F, h * 0.19F}, Color::Rgb(198, 239, 206), CornerRadii{2.0F});
        p.DrawBorder({w * 0.14F, h * 0.16F, w * 0.72F, h * 0.19F}, Color::Rgb(33, 115, 70), thin, CornerRadii{2.0F});
        p.DrawRect({w * 0.14F, h * 0.41F, w * 0.72F, h * 0.19F}, Color::Rgb(255, 235, 156), CornerRadii{2.0F});
        p.DrawBorder({w * 0.14F, h * 0.41F, w * 0.72F, h * 0.19F}, Color::Rgb(180, 128, 12), thin, CornerRadii{2.0F});
        p.DrawRect({w * 0.14F, h * 0.66F, w * 0.72F, h * 0.19F}, Color::Rgb(217, 225, 242), CornerRadii{2.0F});
        p.DrawBorder({w * 0.14F, h * 0.66F, w * 0.72F, h * 0.19F}, Color::Rgb(43, 87, 154), thin, CornerRadii{2.0F});
        break;
      case IconKind::AlignLeft:
        p.DrawLine({w * 0.16F, h * 0.24F}, {w * 0.84F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.46F}, {w * 0.62F, h * 0.46F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.68F}, {w * 0.78F, h * 0.68F}, color, st);
        break;
      case IconKind::AlignCenter:
        p.DrawLine({w * 0.16F, h * 0.24F}, {w * 0.84F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.26F, h * 0.46F}, {w * 0.74F, h * 0.46F}, color, st);
        p.DrawLine({w * 0.20F, h * 0.68F}, {w * 0.80F, h * 0.68F}, color, st);
        break;
      case IconKind::AlignRight:
        p.DrawLine({w * 0.16F, h * 0.24F}, {w * 0.84F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.38F, h * 0.46F}, {w * 0.84F, h * 0.46F}, color, st);
        p.DrawLine({w * 0.22F, h * 0.68F}, {w * 0.84F, h * 0.68F}, color, st);
        break;
      case IconKind::AlignJustify:
        p.DrawLine({w * 0.16F, h * 0.22F}, {w * 0.84F, h * 0.22F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.42F}, {w * 0.84F, h * 0.42F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.62F}, {w * 0.84F, h * 0.62F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.80F}, {w * 0.84F, h * 0.80F}, color, st);
        break;
      case IconKind::BulletList:
        p.DrawCircle({w * 0.20F, h * 0.26F}, 1.4F, color);
        p.DrawCircle({w * 0.20F, h * 0.50F}, 1.4F, color);
        p.DrawCircle({w * 0.20F, h * 0.74F}, 1.4F, color);
        p.DrawLine({w * 0.36F, h * 0.26F}, {w * 0.84F, h * 0.26F}, color, st);
        p.DrawLine({w * 0.36F, h * 0.50F}, {w * 0.84F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.36F, h * 0.74F}, {w * 0.84F, h * 0.74F}, color, st);
        break;
      case IconKind::NumberList:
        p.DrawLine({w * 0.18F, h * 0.22F}, {w * 0.22F, h * 0.30F}, color, thin);
        p.DrawLine({w * 0.18F, h * 0.50F}, {w * 0.24F, h * 0.50F}, color, thin);
        p.DrawLine({w * 0.18F, h * 0.74F}, {w * 0.24F, h * 0.74F}, color, thin);
        p.DrawLine({w * 0.38F, h * 0.26F}, {w * 0.84F, h * 0.26F}, color, st);
        p.DrawLine({w * 0.38F, h * 0.50F}, {w * 0.84F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.38F, h * 0.74F}, {w * 0.84F, h * 0.74F}, color, st);
        break;
      case IconKind::CheckList:
        p.DrawBorder({w * 0.14F, h * 0.20F, w * 0.22F, h * 0.22F}, color, thin, CornerRadii{1.0F});
        p.DrawBorder({w * 0.14F, h * 0.56F, w * 0.22F, h * 0.22F}, color, thin, CornerRadii{1.0F});
        p.DrawLine({w * 0.44F, h * 0.31F}, {w * 0.86F, h * 0.31F}, color, st);
        p.DrawLine({w * 0.44F, h * 0.67F}, {w * 0.86F, h * 0.67F}, color, st);
        break;
      case IconKind::IndentInc:
        p.DrawLine({w * 0.16F, h * 0.24F}, {w * 0.84F, h * 0.24F}, color, thin);
        p.DrawLine({w * 0.42F, h * 0.50F}, {w * 0.84F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.76F}, {w * 0.84F, h * 0.76F}, color, thin);
        p.DrawLine({w * 0.16F, h * 0.50F}, {w * 0.32F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.24F, h * 0.42F}, {w * 0.32F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.24F, h * 0.58F}, {w * 0.32F, h * 0.50F}, color, st);
        break;
      case IconKind::IndentDec:
        p.DrawLine({w * 0.16F, h * 0.24F}, {w * 0.84F, h * 0.24F}, color, thin);
        p.DrawLine({w * 0.42F, h * 0.50F}, {w * 0.84F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.76F}, {w * 0.84F, h * 0.76F}, color, thin);
        p.DrawLine({w * 0.16F, h * 0.50F}, {w * 0.32F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.24F, h * 0.42F}, {w * 0.16F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.24F, h * 0.58F}, {w * 0.16F, h * 0.50F}, color, st);
        break;
      case IconKind::ParaPlus:
        p.DrawLine({w * 0.16F, h * 0.26F}, {w * 0.64F, h * 0.26F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.50F}, {w * 0.52F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.74F, h * 0.46F}, {w * 0.74F, h * 0.82F}, color, st);
        p.DrawLine({w * 0.56F, h * 0.64F}, {w * 0.92F, h * 0.64F}, color, st);
        break;
      case IconKind::Table:
      case IconKind::Grid:
        p.DrawBorder({w * 0.15F, h * 0.18F, w * 0.70F, h * 0.64F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.15F, h * 0.40F}, {w * 0.85F, h * 0.40F}, color, thin);
        p.DrawLine({w * 0.15F, h * 0.61F}, {w * 0.85F, h * 0.61F}, color, thin);
        p.DrawLine({w * 0.40F, h * 0.18F}, {w * 0.40F, h * 0.82F}, color, thin);
        p.DrawLine({w * 0.64F, h * 0.18F}, {w * 0.64F, h * 0.82F}, color, thin);
        break;
      case IconKind::Picture:
        p.DrawBorder({w * 0.14F, h * 0.18F, w * 0.72F, h * 0.64F}, color, st, CornerRadii{2.0F});
        p.DrawCircle({w * 0.34F, h * 0.38F}, w * 0.08F, color);
        p.DrawLine({w * 0.20F, h * 0.74F}, {w * 0.46F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.46F, h * 0.50F}, {w * 0.60F, h * 0.62F}, color, st);
        p.DrawLine({w * 0.60F, h * 0.62F}, {w * 0.76F, h * 0.44F}, color, st);
        p.DrawLine({w * 0.76F, h * 0.44F}, {w * 0.84F, h * 0.74F}, color, st);
        break;
      case IconKind::Video:
        p.DrawBorder({w * 0.12F, h * 0.22F, w * 0.76F, h * 0.56F}, color, st, CornerRadii{2.5F});
        p.DrawLine({w * 0.42F, h * 0.37F}, {w * 0.64F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.64F, h * 0.50F}, {w * 0.42F, h * 0.63F}, color, st);
        p.DrawLine({w * 0.42F, h * 0.37F}, {w * 0.42F, h * 0.63F}, color, st);
        break;
      case IconKind::Chart:
        p.DrawLine({w * 0.16F, h * 0.82F}, {w * 0.86F, h * 0.82F}, color, st);
        p.DrawRect({w * 0.22F, h * 0.52F, w * 0.14F, h * 0.28F}, color, CornerRadii{1.0F});
        p.DrawRect({w * 0.44F, h * 0.34F, w * 0.14F, h * 0.46F}, color, CornerRadii{1.0F});
        p.DrawRect({w * 0.66F, h * 0.20F, w * 0.14F, h * 0.60F}, color, CornerRadii{1.0F});
        break;
      case IconKind::Link:
        p.DrawBorder({w * 0.14F, h * 0.38F, w * 0.36F, h * 0.24F}, color, st, CornerRadii{4.0F});
        p.DrawBorder({w * 0.50F, h * 0.38F, w * 0.36F, h * 0.24F}, color, st, CornerRadii{4.0F});
        p.DrawLine({w * 0.38F, h * 0.50F}, {w * 0.62F, h * 0.50F}, color, st);
        break;
      case IconKind::Divider:
        p.DrawLine({w * 0.14F, h * 0.50F}, {w * 0.86F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.26F, h * 0.28F}, {w * 0.74F, h * 0.28F}, color, thin);
        p.DrawLine({w * 0.26F, h * 0.72F}, {w * 0.74F, h * 0.72F}, color, thin);
        break;
      case IconKind::HeaderFooter:
        p.DrawBorder({w * 0.20F, h * 0.14F, w * 0.60F, h * 0.72F}, color, st, CornerRadii{1.5F});
        p.DrawRect({w * 0.28F, h * 0.22F, w * 0.44F, h * 0.10F}, color, CornerRadii{1.0F});
        p.DrawRect({w * 0.28F, h * 0.68F, w * 0.44F, h * 0.10F}, color, CornerRadii{1.0F});
        break;
      case IconKind::PageBreak:
        p.DrawLine({w * 0.20F, h * 0.16F}, {w * 0.80F, h * 0.16F}, color, thin);
        p.DrawLine({w * 0.20F, h * 0.16F}, {w * 0.20F, h * 0.38F}, color, thin);
        p.DrawLine({w * 0.80F, h * 0.16F}, {w * 0.80F, h * 0.38F}, color, thin);
        p.DrawLine({w * 0.14F, h * 0.50F}, {w * 0.34F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.44F, h * 0.50F}, {w * 0.58F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.68F, h * 0.50F}, {w * 0.86F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.20F, h * 0.62F}, {w * 0.20F, h * 0.84F}, color, thin);
        p.DrawLine({w * 0.80F, h * 0.62F}, {w * 0.80F, h * 0.84F}, color, thin);
        p.DrawLine({w * 0.20F, h * 0.84F}, {w * 0.80F, h * 0.84F}, color, thin);
        break;
      case IconKind::TextBox:
        p.DrawBorder({w * 0.16F, h * 0.20F, w * 0.68F, h * 0.60F}, color, st, CornerRadii{2.0F});
        p.DrawLine({w * 0.32F, h * 0.38F}, {w * 0.68F, h * 0.38F}, color, st);
        p.DrawLine({w * 0.50F, h * 0.38F}, {w * 0.50F, h * 0.66F}, color, st);
        break;
      case IconKind::Trash:
        p.DrawLine({w * 0.22F, h * 0.28F}, {w * 0.78F, h * 0.28F}, color, st);
        p.DrawLine({w * 0.38F, h * 0.18F}, {w * 0.62F, h * 0.18F}, color, st);
        p.DrawBorder({w * 0.28F, h * 0.28F, w * 0.44F, h * 0.54F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.44F, h * 0.42F}, {w * 0.44F, h * 0.68F}, color, thin);
        p.DrawLine({w * 0.56F, h * 0.42F}, {w * 0.56F, h * 0.68F}, color, thin);
        break;
      case IconKind::Check:
        p.DrawLine({w * 0.20F, h * 0.52F}, {w * 0.42F, h * 0.74F}, color, st);
        p.DrawLine({w * 0.42F, h * 0.74F}, {w * 0.82F, h * 0.28F}, color, st);
        break;
      case IconKind::Close:
        p.DrawLine({w * 0.26F, h * 0.26F}, {w * 0.74F, h * 0.74F}, color, st);
        p.DrawLine({w * 0.74F, h * 0.26F}, {w * 0.26F, h * 0.74F}, color, st);
        break;
      case IconKind::Comment:
        p.DrawBorder({w * 0.16F, h * 0.20F, w * 0.68F, h * 0.48F}, color, st, CornerRadii{2.5F});
        p.DrawLine({w * 0.32F, h * 0.68F}, {w * 0.24F, h * 0.84F}, color, st);
        p.DrawLine({w * 0.24F, h * 0.84F}, {w * 0.48F, h * 0.68F}, color, st);
        break;
      case IconKind::TrackEdit:
        p.DrawLine({w * 0.22F, h * 0.76F}, {w * 0.74F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.62F, h * 0.20F}, {w * 0.78F, h * 0.36F}, color, st);
        p.DrawLine({w * 0.18F, h * 0.84F}, {w * 0.82F, h * 0.84F}, color, thin);
        break;
      case IconKind::PageLayout:
        p.DrawBorder({w * 0.22F, h * 0.14F, w * 0.56F, h * 0.72F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.34F, h * 0.34F}, {w * 0.66F, h * 0.34F}, color, thin);
        p.DrawLine({w * 0.34F, h * 0.50F}, {w * 0.66F, h * 0.50F}, color, thin);
        p.DrawLine({w * 0.34F, h * 0.66F}, {w * 0.54F, h * 0.66F}, color, thin);
        break;
      case IconKind::WebLayout:
        p.DrawBorder({w * 0.14F, h * 0.20F, w * 0.72F, h * 0.60F}, color, st, CornerRadii{2.0F});
        p.DrawLine({w * 0.14F, h * 0.38F}, {w * 0.86F, h * 0.38F}, color, thin);
        p.DrawLine({w * 0.26F, h * 0.54F}, {w * 0.74F, h * 0.54F}, color, thin);
        p.DrawLine({w * 0.26F, h * 0.68F}, {w * 0.62F, h * 0.68F}, color, thin);
        break;
      case IconKind::Ruler:
        p.DrawBorder({w * 0.12F, h * 0.34F, w * 0.76F, h * 0.32F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.30F, h * 0.34F}, {w * 0.30F, h * 0.52F}, color, thin);
        p.DrawLine({w * 0.50F, h * 0.34F}, {w * 0.50F, h * 0.56F}, color, thin);
        p.DrawLine({w * 0.70F, h * 0.34F}, {w * 0.70F, h * 0.52F}, color, thin);
        break;
      case IconKind::Margins:
        p.DrawBorder({w * 0.18F, h * 0.14F, w * 0.64F, h * 0.72F}, color, st, CornerRadii{1.5F});
        p.DrawBorder({w * 0.32F, h * 0.28F, w * 0.36F, h * 0.44F}, color, thin, CornerRadii{0.5F});
        break;
      case IconKind::Orient:
        p.DrawBorder({w * 0.14F, h * 0.26F, w * 0.72F, h * 0.48F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.30F, h * 0.46F}, {w * 0.70F, h * 0.46F}, color, thin);
        p.DrawLine({w * 0.30F, h * 0.60F}, {w * 0.58F, h * 0.60F}, color, thin);
        break;
      case IconKind::Watermark:
        p.DrawBorder({w * 0.20F, h * 0.14F, w * 0.60F, h * 0.72F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.30F, h * 0.68F}, {w * 0.70F, h * 0.32F}, color, st);
        break;
      case IconKind::Palette:
        p.DrawBorder({w * 0.16F, h * 0.16F, w * 0.68F, h * 0.68F}, color, st, CornerRadii{w * 0.34F});
        p.DrawCircle({w * 0.38F, h * 0.40F}, 1.5F, color);
        p.DrawCircle({w * 0.58F, h * 0.36F}, 1.5F, color);
        p.DrawCircle({w * 0.64F, h * 0.54F}, 1.5F, color);
        break;
      case IconKind::AutoSum:
        p.DrawLine({w * 0.76F, h * 0.22F}, {w * 0.26F, h * 0.22F}, color, st);
        p.DrawLine({w * 0.26F, h * 0.22F}, {w * 0.56F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.56F, h * 0.50F}, {w * 0.26F, h * 0.78F}, color, st);
        p.DrawLine({w * 0.26F, h * 0.78F}, {w * 0.76F, h * 0.78F}, color, st);
        break;
      case IconKind::FormulaFx:
        p.DrawLine({w * 0.22F, h * 0.76F}, {w * 0.34F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.34F, h * 0.24F}, {w * 0.48F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.20F, h * 0.48F}, {w * 0.42F, h * 0.48F}, color, st);
        p.DrawLine({w * 0.56F, h * 0.44F}, {w * 0.80F, h * 0.76F}, color, st);
        p.DrawLine({w * 0.80F, h * 0.44F}, {w * 0.56F, h * 0.76F}, color, st);
        break;
      case IconKind::RowPlus:
        p.DrawBorder({w * 0.14F, h * 0.22F, w * 0.72F, h * 0.26F}, color, st, CornerRadii{1.0F});
        p.DrawLine({w * 0.50F, h * 0.58F}, {w * 0.50F, h * 0.86F}, color, st);
        p.DrawLine({w * 0.36F, h * 0.72F}, {w * 0.64F, h * 0.72F}, color, st);
        break;
      case IconKind::ColPlus:
        p.DrawBorder({w * 0.18F, h * 0.16F, w * 0.28F, h * 0.68F}, color, st, CornerRadii{1.0F});
        p.DrawLine({w * 0.70F, h * 0.36F}, {w * 0.70F, h * 0.64F}, color, st);
        p.DrawLine({w * 0.56F, h * 0.50F}, {w * 0.84F, h * 0.50F}, color, st);
        break;
      case IconKind::Freeze:
        p.DrawBorder({w * 0.14F, h * 0.18F, w * 0.72F, h * 0.64F}, color, st, CornerRadii{1.5F});
        p.DrawRect({w * 0.16F, h * 0.20F, w * 0.68F, h * 0.20F}, Color{color.red, color.green, color.blue, 0.28F});
        p.DrawLine({w * 0.14F, h * 0.40F}, {w * 0.86F, h * 0.40F}, color, st);
        break;
      case IconKind::SortAsc:
        p.DrawLine({w * 0.32F, h * 0.76F}, {w * 0.32F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.18F, h * 0.38F}, {w * 0.32F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.46F, h * 0.38F}, {w * 0.32F, h * 0.24F}, color, st);
        p.DrawLine({w * 0.58F, h * 0.34F}, {w * 0.84F, h * 0.34F}, color, thin);
        p.DrawLine({w * 0.58F, h * 0.54F}, {w * 0.78F, h * 0.54F}, color, thin);
        p.DrawLine({w * 0.58F, h * 0.74F}, {w * 0.70F, h * 0.74F}, color, thin);
        break;
      case IconKind::SortDesc:
        p.DrawLine({w * 0.32F, h * 0.24F}, {w * 0.32F, h * 0.76F}, color, st);
        p.DrawLine({w * 0.18F, h * 0.62F}, {w * 0.32F, h * 0.76F}, color, st);
        p.DrawLine({w * 0.46F, h * 0.62F}, {w * 0.32F, h * 0.76F}, color, st);
        p.DrawLine({w * 0.58F, h * 0.34F}, {w * 0.70F, h * 0.34F}, color, thin);
        p.DrawLine({w * 0.58F, h * 0.54F}, {w * 0.78F, h * 0.54F}, color, thin);
        p.DrawLine({w * 0.58F, h * 0.74F}, {w * 0.84F, h * 0.74F}, color, thin);
        break;
      case IconKind::Dedup:
        p.DrawLine({w * 0.16F, h * 0.28F}, {w * 0.84F, h * 0.28F}, color, st);
        p.DrawLine({w * 0.26F, h * 0.50F}, {w * 0.74F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.38F, h * 0.72F}, {w * 0.62F, h * 0.72F}, color, st);
        break;
      case IconKind::SheetPlus:
      case IconKind::SlidePlus:
        p.DrawBorder({w * 0.14F, h * 0.22F, w * 0.72F, h * 0.56F}, color, st, CornerRadii{2.0F});
        p.DrawLine({w * 0.50F, h * 0.36F}, {w * 0.50F, h * 0.64F}, color, st);
        p.DrawLine({w * 0.36F, h * 0.50F}, {w * 0.64F, h * 0.50F}, color, st);
        break;
      case IconKind::Duplicate:
        p.DrawBorder({w * 0.32F, h * 0.30F, w * 0.52F, h * 0.48F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.18F, h * 0.20F}, {w * 0.68F, h * 0.20F}, color, thin);
        p.DrawLine({w * 0.18F, h * 0.20F}, {w * 0.18F, h * 0.62F}, color, thin);
        break;
      case IconKind::ArrowUp:
        p.DrawLine({w * 0.50F, h * 0.22F}, {w * 0.50F, h * 0.78F}, color, st);
        p.DrawLine({w * 0.28F, h * 0.44F}, {w * 0.50F, h * 0.22F}, color, st);
        p.DrawLine({w * 0.72F, h * 0.44F}, {w * 0.50F, h * 0.22F}, color, st);
        break;
      case IconKind::ArrowDown:
        p.DrawLine({w * 0.50F, h * 0.22F}, {w * 0.50F, h * 0.78F}, color, st);
        p.DrawLine({w * 0.28F, h * 0.56F}, {w * 0.50F, h * 0.78F}, color, st);
        p.DrawLine({w * 0.72F, h * 0.56F}, {w * 0.50F, h * 0.78F}, color, st);
        break;
      case IconKind::Notes:
        p.DrawBorder({w * 0.16F, h * 0.18F, w * 0.68F, h * 0.64F}, color, st, CornerRadii{1.5F});
        p.DrawLine({w * 0.16F, h * 0.56F}, {w * 0.84F, h * 0.56F}, color, thin);
        p.DrawLine({w * 0.28F, h * 0.70F}, {w * 0.72F, h * 0.70F}, color, thin);
        break;
      case IconKind::Play:
        p.DrawLine({w * 0.28F, h * 0.22F}, {w * 0.78F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.78F, h * 0.50F}, {w * 0.28F, h * 0.78F}, color, st);
        p.DrawLine({w * 0.28F, h * 0.22F}, {w * 0.28F, h * 0.78F}, color, st);
        break;
      case IconKind::Sorter:
        p.DrawBorder({w * 0.14F, h * 0.18F, w * 0.30F, h * 0.24F}, color, thin, CornerRadii{1.0F});
        p.DrawBorder({w * 0.56F, h * 0.18F, w * 0.30F, h * 0.24F}, color, thin, CornerRadii{1.0F});
        p.DrawBorder({w * 0.14F, h * 0.56F, w * 0.30F, h * 0.24F}, color, thin, CornerRadii{1.0F});
        p.DrawBorder({w * 0.56F, h * 0.56F, w * 0.30F, h * 0.24F}, color, thin, CornerRadii{1.0F});
        break;
      case IconKind::Sparkle:
        p.DrawLine({w * 0.50F, h * 0.16F}, {w * 0.50F, h * 0.84F}, color, st);
        p.DrawLine({w * 0.16F, h * 0.50F}, {w * 0.84F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.28F, h * 0.28F}, {w * 0.72F, h * 0.72F}, color, thin);
        p.DrawLine({w * 0.72F, h * 0.28F}, {w * 0.28F, h * 0.72F}, color, thin);
        break;
      case IconKind::Search:
        p.DrawBorder({w * 0.20F, h * 0.20F, w * 0.48F, h * 0.48F}, color, st, CornerRadii{w * 0.24F});
        p.DrawLine({w * 0.62F, h * 0.62F}, {w * 0.84F, h * 0.84F}, color, st);
        break;
      case IconKind::ChevronLeft:
        p.DrawLine({w * 0.62F, h * 0.22F}, {w * 0.34F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.34F, h * 0.50F}, {w * 0.62F, h * 0.78F}, color, st);
        break;
      case IconKind::ChevronRight:
        p.DrawLine({w * 0.38F, h * 0.22F}, {w * 0.66F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.66F, h * 0.50F}, {w * 0.38F, h * 0.78F}, color, st);
        break;
      case IconKind::ChevronDown:
        p.DrawLine({w * 0.24F, h * 0.38F}, {w * 0.50F, h * 0.64F}, color, st);
        p.DrawLine({w * 0.50F, h * 0.64F}, {w * 0.76F, h * 0.38F}, color, st);
        break;
      case IconKind::ChevronUp:
        p.DrawLine({w * 0.24F, h * 0.62F}, {w * 0.50F, h * 0.36F}, color, st);
        p.DrawLine({w * 0.50F, h * 0.36F}, {w * 0.76F, h * 0.62F}, color, st);
        break;
      case IconKind::ZoomMinus:
        p.DrawLine({w * 0.22F, h * 0.50F}, {w * 0.78F, h * 0.50F}, color, st);
        break;
      case IconKind::ZoomPlus:
        p.DrawLine({w * 0.22F, h * 0.50F}, {w * 0.78F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.50F, h * 0.22F}, {w * 0.50F, h * 0.78F}, color, st);
        break;
      case IconKind::FileMenu:
        p.DrawLine({w * 0.18F, h * 0.28F}, {w * 0.82F, h * 0.28F}, color, st);
        p.DrawLine({w * 0.18F, h * 0.50F}, {w * 0.82F, h * 0.50F}, color, st);
        p.DrawLine({w * 0.18F, h * 0.72F}, {w * 0.82F, h * 0.72F}, color, st);
        break;
    }
  }).With(Frame{.width = size, .height = size});
}

} // namespace huxerui::office::internal
