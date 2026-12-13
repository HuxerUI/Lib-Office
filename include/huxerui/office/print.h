#pragma once

/// @file
/// @brief Printable document snapshots and default print settings.
///
/// Include <huxerui/office/print.h> or <huxerui/office.h> and link HuxerUI::Office.
/// Register office::Install through the application hooks when using the Office print service.

#include <huxerui/print.h>
#include <huxerui/office/document.h>

namespace huxerui::office {

/// @brief Builds a paginated vector PrintableDocument for HuxerUI::Print from any OfficeDocument.
/// Workbook pagination uses the worksheet's print area or its used extent, with additional
/// pages for overflow on both axes. More than 100,000 pages returns InvalidPageRange.
/// @param doc Source Word, Spreadsheet, or Presentation document.
/// @param active_sheet_index Active worksheet index when doc is a workbook.
/// @return PrintableDocument ready for PrintService::ShowDialogAsync() or SubmitAsync().
print::PrintableDocument BuildPrintableDocument(const OfficeDocument& doc,
                                                std::size_t active_sheet_index = 0);

/// @brief Builds recommended PrintOptions (title, paper size, orientation) for an OfficeDocument.
/// @param doc Source Office document.
/// @param display_name Optional fallback job title.
/// @return Pre-populated PrintOptions.
print::PrintOptions DefaultPrintOptions(const OfficeDocument& doc, std::string display_name = {});

} // namespace huxerui::office
