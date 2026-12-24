#pragma once

#include <app_resources.h>
#include <huxerui/office.h>
#include <huxerui/resource.h>

namespace clear_office {

inline huxerui::office::OfficeDocument LoadDemoDocument(const huxerui::Resources& resources,
                                                        const huxerui::RawResource& resource,
                                                        huxerui::office::DocumentFormat fallback) {
  huxerui::office::ParseOptions options;
  options.extract_media_bytes = true;
  const huxerui::Bytes bytes = resources.GetRawResource(resource).ReadBytes();
  if (auto opened = huxerui::office::OfficeDocument::Open(bytes, options); opened.Succeeded()) {
    return std::move(opened).Value();
  }
  if (fallback == huxerui::office::DocumentFormat::Xlsx) return huxerui::office::OfficeDocument::CreateWorkbook();
  if (fallback == huxerui::office::DocumentFormat::Pptx) return huxerui::office::OfficeDocument::CreatePresentation();
  return huxerui::office::OfficeDocument::CreateWord();
}

inline huxerui::office::OfficeDocument LoadDemoWordDoc(const huxerui::Resources& resources) {
  return LoadDemoDocument(resources, app::raw::spec_docx, huxerui::office::DocumentFormat::Docx);
}

inline huxerui::office::OfficeDocument LoadDemoWorkbook(const huxerui::Resources& resources) {
  return LoadDemoDocument(resources, app::raw::financials_xlsx, huxerui::office::DocumentFormat::Xlsx);
}

inline huxerui::office::OfficeDocument LoadDemoDeck(const huxerui::Resources& resources) {
  return LoadDemoDocument(resources, app::raw::roadmap_pptx, huxerui::office::DocumentFormat::Pptx);
}

} // namespace clear_office
