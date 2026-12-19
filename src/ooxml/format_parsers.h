#pragma once

#include <functional>
#include <memory>
#include <vector>

#include <huxerui/office/document.h>
#include <huxerui/office/package.h>
#include "ooxml/opc.h"

namespace huxerui::office::internal {

OfficeResult<void> ParseDocxPackage(const PackageImpl& pkg,
                                    const ParseOptions& options,
                                    OfficeDocument& doc, bool& truncated);

OfficeResult<void> StreamDocxBlocks(const PackageImpl& pkg,
                                    std::function<bool(const DocumentBlock&)> on_block);

OfficeResult<void> ParseXlsxPackage(const PackageImpl& pkg,
                                    const ParseOptions& options,
                                    OfficeDocument& doc, bool& truncated);

void ReadSlideTiming(pugi::xml_node root, Slide& slide);

bool MatchesSourceChart(const PackageImpl& pkg, const Slide& slide, const SlideElement& element);

OfficeResult<void> ParsePptxPackage(const PackageImpl& pkg,
                                    const ParseOptions& options,
                                    OfficeDocument& doc);

} // namespace huxerui::office::internal
