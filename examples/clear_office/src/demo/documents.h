#pragma once

#include <huxerui/office.h>
#include <huxerui/resource.h>

namespace clear_office {

huxerui::office::OfficeDocument BuildDemoWordDoc(const huxerui::Resources& resources);

huxerui::office::OfficeDocument BuildDemoWorkbook(const huxerui::Resources& resources);

huxerui::office::OfficeDocument BuildDemoDeck(const huxerui::Resources& resources);

} // namespace clear_office
