#pragma once

#include <functional>
#include <memory>
#include <vector>

#include <huxerui/office/model.h>
#include <huxerui/office/package.h>
#include "internal/opc.h"

namespace huxerui::office::internal {

OfficeResult<void> ParseDocxPackage(const PackageState& pkg,
                                    const ParseOptions& options,
                                    OfficeDocument& doc);

OfficeResult<void> StreamDocxBlocks(const PackageState& pkg,
                                    std::function<bool(const DocumentBlock&)> on_block);

OfficeResult<void> ParseXlsxPackage(const PackageState& pkg,
                                    const ParseOptions& options,
                                    OfficeDocument& doc);

OfficeResult<void> ParsePptxPackage(const PackageState& pkg,
                                    const ParseOptions& options,
                                    OfficeDocument& doc);

} // namespace huxerui::office::internal
