#pragma once

#include "test_support.h"

#include <huxerui/huxerui.h>
#include <huxerui/testing/ui_test.h>

namespace office_test {

class OfficeResources final : public huxerui::PlatformResources {
public:
  huxerui::ResourceConfiguration Configuration() const override { return {}; }

  std::optional<huxerui::InputStream> OpenRead(std::string_view path) override {
    auto stream = huxerui::File(OFFICE_TEST_RESOURCES).Resolve(path).OpenRead();
    if (stream.Succeeded()) return std::move(stream.Value());
    if (stream.Error().code == huxerui::IoErrorCode::NotFound) return std::nullopt;
    throw std::runtime_error(stream.Error().message);
  }
};

} // namespace office_test
