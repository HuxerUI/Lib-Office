#pragma once

#include <huxerui/office.h>

#include "internal/zip.h"

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <iostream>
#include <string>
#include <string_view>
#include <vector>

namespace office_compat {

inline int g_failures = 0;
inline int g_checks = 0;

inline void Check(bool cond, const char* expr, const char* file, int line) {
  ++g_checks;
  if (!cond) {
    std::cerr << "[FAIL] " << file << ":" << line << ": " << expr << "\n";
    ++g_failures;
  }
}

inline bool Near(double a, double b, double eps = 0.01) {
  return std::isfinite(a) && std::isfinite(b) && std::fabs(a - b) <= eps;
}

inline bool Contains(std::string_view hay, std::string_view needle) {
  return hay.find(needle) != std::string_view::npos;
}

inline huxerui::Bytes StrToBytes(std::string_view s) {
  huxerui::Bytes out(s.size());
  if (!s.empty()) std::memcpy(out.data(), s.data(), s.size());
  return out;
}

inline huxerui::Bytes SamplePng1x1() {
  static constexpr unsigned char kPng[] = {
      0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
      0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
      0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
      0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
      0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41,
      0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
      0x00, 0x03, 0x01, 0x01, 0x00, 0x18, 0xDD, 0x8D,
      0xB0, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E,
      0x44, 0xAE, 0x42, 0x60, 0x82,
  };
  huxerui::Bytes out(sizeof(kPng));
  std::memcpy(out.data(), kPng, sizeof(kPng));
  return out;
}

class ZipBuilder {
public:
  ZipBuilder& AddText(std::string path, std::string_view content, bool compress = true) {
    entries_.push_back(huxerui::office::internal::ZipWriteEntry{
        .path = std::move(path),
        .data = StrToBytes(content),
        .compress = compress,
    });
    return *this;
  }

  ZipBuilder& AddBytes(std::string path, huxerui::Bytes data, bool compress = true) {
    entries_.push_back(huxerui::office::internal::ZipWriteEntry{
        .path = std::move(path),
        .data = std::move(data),
        .compress = compress,
    });
    return *this;
  }

  huxerui::Bytes Build() const {
    auto res = huxerui::office::internal::BuildZipArchive(entries_);
    Check(res.Succeeded(), "BuildZipArchive succeeded", __FILE__, __LINE__);
    return res.Succeeded() ? std::move(res.Value()) : huxerui::Bytes{};
  }

  // Raw stored (method 0) PKZIP writer for fixtures that intentionally contain
  // WPS Windows backslashes or adversarial path-traversal entry names rejected by ZipWriter.
  huxerui::Bytes BuildRaw() const {
    auto crc32_of = [](const std::vector<std::byte>& data) -> std::uint32_t {
      std::uint32_t crc = 0xFFFFFFFFU;
      for (std::byte b : data) {
        crc ^= static_cast<std::uint8_t>(b);
        for (int k = 0; k < 8; ++k) crc = (crc >> 1) ^ (0xEDB88320U & (0U - (crc & 1U)));
      }
      return ~crc;
    };
    std::vector<std::uint8_t> out;
    auto push16 = [&](std::uint16_t v) {
      out.push_back(static_cast<std::uint8_t>(v & 0xFFU));
      out.push_back(static_cast<std::uint8_t>((v >> 8) & 0xFFU));
    };
    auto push32 = [&](std::uint32_t v) {
      out.push_back(static_cast<std::uint8_t>(v & 0xFFU));
      out.push_back(static_cast<std::uint8_t>((v >> 8) & 0xFFU));
      out.push_back(static_cast<std::uint8_t>((v >> 16) & 0xFFU));
      out.push_back(static_cast<std::uint8_t>((v >> 24) & 0xFFU));
    };
    struct CentralRec {
      std::uint32_t crc;
      std::uint32_t size;
      std::uint32_t offset;
      std::string name;
    };
    std::vector<CentralRec> recs;
    for (const auto& e : entries_) {
      const std::uint32_t off = static_cast<std::uint32_t>(out.size());
      const std::uint32_t crc = crc32_of(e.data);
      const std::uint32_t sz = static_cast<std::uint32_t>(e.data.size());
      push32(0x04034B50U);
      push16(20);
      push16(0);
      push16(0);
      push16(0);
      push16(0);
      push32(crc);
      push32(sz);
      push32(sz);
      push16(static_cast<std::uint16_t>(e.path.size()));
      push16(0);
      out.insert(out.end(), e.path.begin(), e.path.end());
      for (std::byte b : e.data) out.push_back(static_cast<std::uint8_t>(b));
      recs.push_back({crc, sz, off, e.path});
    }
    const std::uint32_t cd_off = static_cast<std::uint32_t>(out.size());
    for (const auto& r : recs) {
      push32(0x02014B50U);
      push16(20);
      push16(20);
      push16(0);
      push16(0);
      push16(0);
      push16(0);
      push32(r.crc);
      push32(r.size);
      push32(r.size);
      push16(static_cast<std::uint16_t>(r.name.size()));
      push16(0);
      push16(0);
      push16(0);
      push16(0);
      push32(0);
      push32(r.offset);
      out.insert(out.end(), r.name.begin(), r.name.end());
    }
    const std::uint32_t cd_sz = static_cast<std::uint32_t>(out.size()) - cd_off;
    push32(0x06054B50U);
    push16(0);
    push16(0);
    push16(static_cast<std::uint16_t>(recs.size()));
    push16(static_cast<std::uint16_t>(recs.size()));
    push32(cd_sz);
    push32(cd_off);
    push16(0);
    huxerui::Bytes bytes(out.size());
    if (!out.empty()) std::memcpy(bytes.data(), out.data(), out.size());
    return bytes;
  }

private:
  std::vector<huxerui::office::internal::ZipWriteEntry> entries_;
};

void RunDocxCompatCorpus();
void RunXlsxCompatCorpus();
void RunPptxCompatCorpus();
void RunAdversarialFuzzCorpus();
void RunLayoutMicroTeXAndConcurrencyCorpus();
void RunGoldenFixturesCorpus();

} // namespace office_compat

#define EXPECT(expr) ::office_compat::Check(static_cast<bool>(expr), #expr, __FILE__, __LINE__)
