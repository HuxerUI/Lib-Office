#pragma once

#include <huxerui/office/presentation/model.h>

#include <charconv>
#include <unordered_set>

namespace huxerui::office::internal {

// Presentation order changes independently of the numeric p:sldId identifier.
class SlideIds {
public:
  explicit SlideIds(const Presentation& deck) {
    for (const auto& slide : deck.slides) {
      std::uint32_t id = 0;
      const auto& text = slide.slide_id;
      const auto end = text.data() + text.size();
      const auto parsed = std::from_chars(text.data(), end, id);
      if (parsed.ec != std::errc{} || parsed.ptr != end || id < 256 || id >= 0x80000000U ||
          !used_.insert(id).second) id = 0;
      ids_.push_back(id);
    }
  }

  std::uint32_t Next() {
    while (used_.contains(next_)) ++next_;
    return next_++;
  }

  std::uint32_t At(std::size_t index) {
    auto& id = ids_[index];
    if (!id) id = Next();
    return id;
  }

private:
  std::vector<std::uint32_t> ids_;
  std::unordered_set<std::uint32_t> used_;
  std::uint32_t next_ = 256;
};

} // namespace huxerui::office::internal
