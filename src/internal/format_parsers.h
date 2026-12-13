#pragma once

#include <functional>
#include <memory>
#include <vector>

#include <huxerui/office/document.h>
#include <huxerui/office/package.h>
#include "internal/opc.h"

namespace huxerui::office::internal {

OfficeResult<void> ParseDocxPackage(const PackageImpl& pkg,
                                    const ParseOptions& options,
                                    OfficeDocument& doc);

OfficeResult<void> StreamDocxBlocks(const PackageImpl& pkg,
                                    std::function<bool(const DocumentBlock&)> on_block);

OfficeResult<void> ParseXlsxPackage(const PackageImpl& pkg,
                                    const ParseOptions& options,
                                    OfficeDocument& doc);

OfficeResult<void> ParsePptxPackage(const PackageImpl& pkg,
                                    const ParseOptions& options,
                                    OfficeDocument& doc);

} // namespace huxerui::office::internal
