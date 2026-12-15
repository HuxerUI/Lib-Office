#include "internal/ooxml_crypto.h"
#include "internal/xml_util.h"

#include <mbedtls/aes.h>
#include <mbedtls/base64.h>
#include <mbedtls/ctr_drbg.h>
#include <mbedtls/entropy.h>
#include <mbedtls/md.h>
#include <mbedtls/platform_util.h>
#include <pugixml.hpp>

#include <algorithm>
#include <array>
#include <cstdint>
#include <cstring>
#include <random>
#include <sstream>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

namespace huxerui::office::internal {

namespace {

// ============================================================================
// Endian & UTF-16LE / Base64 Helpers
// ============================================================================

inline std::uint16_t Le16(const std::uint8_t* p) {
  return static_cast<std::uint16_t>(p[0] | (static_cast<std::uint16_t>(p[1]) << 8));
}
inline std::uint32_t Le32(const std::uint8_t* p) {
  return static_cast<std::uint32_t>(p[0]) | (static_cast<std::uint32_t>(p[1]) << 8) |
         (static_cast<std::uint32_t>(p[2]) << 16) | (static_cast<std::uint32_t>(p[3]) << 24);
}
inline std::uint64_t Le64(const std::uint8_t* p) {
  return static_cast<std::uint64_t>(Le32(p)) | (static_cast<std::uint64_t>(Le32(p + 4)) << 32);
}
inline void PutLe16(std::uint8_t* p, std::uint16_t v) {
  p[0] = static_cast<std::uint8_t>(v & 0xFF);
  p[1] = static_cast<std::uint8_t>((v >> 8) & 0xFF);
}
inline void PutLe32(std::uint8_t* p, std::uint32_t v) {
  p[0] = static_cast<std::uint8_t>(v & 0xFF);
  p[1] = static_cast<std::uint8_t>((v >> 8) & 0xFF);
  p[2] = static_cast<std::uint8_t>((v >> 16) & 0xFF);
  p[3] = static_cast<std::uint8_t>((v >> 24) & 0xFF);
}
inline void PutLe64(std::uint8_t* p, std::uint64_t v) {
  PutLe32(p, static_cast<std::uint32_t>(v & 0xFFFFFFFFULL));
  PutLe32(p + 4, static_cast<std::uint32_t>(v >> 32));
}

std::vector<std::uint8_t> Utf8ToUtf16LeBytes(std::string_view utf8) {
  std::vector<std::uint8_t> out;
  out.reserve(utf8.size() * 2);
  auto emit16 = [&](std::uint16_t u) {
    out.push_back(static_cast<std::uint8_t>(u & 0xFF));
    out.push_back(static_cast<std::uint8_t>((u >> 8) & 0xFF));
  };
  std::size_t i = 0;
  while (i < utf8.size()) {
    const unsigned char b0 = static_cast<unsigned char>(utf8[i++]);
    std::uint32_t cp = b0;
    if ((b0 & 0xE0) == 0xC0 && i < utf8.size()) {
      cp = ((b0 & 0x1FU) << 6) | (static_cast<unsigned char>(utf8[i++]) & 0x3FU);
    } else if ((b0 & 0xF0) == 0xE0 && i + 1 < utf8.size()) {
      const unsigned char b1 = static_cast<unsigned char>(utf8[i++]);
      const unsigned char b2 = static_cast<unsigned char>(utf8[i++]);
      cp = ((b0 & 0x0FU) << 12) | ((b1 & 0x3FU) << 6) | (b2 & 0x3FU);
    } else if ((b0 & 0xF8) == 0xF0 && i + 2 < utf8.size()) {
      const unsigned char b1 = static_cast<unsigned char>(utf8[i++]);
      const unsigned char b2 = static_cast<unsigned char>(utf8[i++]);
      const unsigned char b3 = static_cast<unsigned char>(utf8[i++]);
      cp = ((b0 & 0x07U) << 18) | ((b1 & 0x3FU) << 12) | ((b2 & 0x3FU) << 6) | (b3 & 0x3FU);
    }
    if (cp <= 0xFFFF) {
      emit16(static_cast<std::uint16_t>(cp));
    } else {
      const std::uint32_t adj = cp - 0x10000;
      emit16(static_cast<std::uint16_t>(0xD800 + (adj >> 10)));
      emit16(static_cast<std::uint16_t>(0xDC00 + (adj & 0x3FF)));
    }
  }
  return out;
}

std::string Base64Encode(std::span<const std::uint8_t> in) {
  if (in.empty()) return {};
  std::size_t out_len = 0;
  mbedtls_base64_encode(nullptr, 0, &out_len, in.data(), in.size());
  std::string out(out_len, '\0');
  if (mbedtls_base64_encode(reinterpret_cast<unsigned char*>(out.data()), out.size(), &out_len,
                            in.data(), in.size()) != 0) {
    return {};
  }
  out.resize(out_len);
  return out;
}

std::vector<std::uint8_t> Base64Decode(std::string_view s) {
  // Strip whitespace so multi-line XML base64 values decode cleanly
  std::string clean;
  clean.reserve(s.size());
  for (char c : s) {
    if (c > ' ') clean.push_back(c);
  }
  if (clean.empty()) return {};
  std::size_t out_len = 0;
  (void)mbedtls_base64_decode(nullptr, 0, &out_len,
                              reinterpret_cast<const unsigned char*>(clean.data()), clean.size());
  std::vector<std::uint8_t> out(out_len);
  if (mbedtls_base64_decode(out.data(), out.size(), &out_len,
                            reinterpret_cast<const unsigned char*>(clean.data()), clean.size()) != 0) {
    return {};
  }
  out.resize(out_len);
  return out;
}

// ============================================================================
// mbedTLS Hardware-Accelerated SHA-1, SHA-256, SHA-512, HMAC & AES-CBC
// ============================================================================

enum class HashAlg { Sha1, Sha256, Sha512 };

const mbedtls_md_info_t* MdInfoFor(HashAlg alg) {
  switch (alg) {
    case HashAlg::Sha1: return mbedtls_md_info_from_type(MBEDTLS_MD_SHA1);
    case HashAlg::Sha256: return mbedtls_md_info_from_type(MBEDTLS_MD_SHA256);
    case HashAlg::Sha512: return mbedtls_md_info_from_type(MBEDTLS_MD_SHA512);
  }
  return mbedtls_md_info_from_type(MBEDTLS_MD_SHA512);
}

std::vector<std::uint8_t> ComputeHash(HashAlg alg, std::span<const std::uint8_t> data) {
  const mbedtls_md_info_t* info = MdInfoFor(alg);
  std::vector<std::uint8_t> out(mbedtls_md_get_size(info), 0);
  if (mbedtls_md(info, data.data(), data.size(), out.data()) != 0) return {};
  return out;
}

std::vector<std::uint8_t> Sha512(std::span<const std::uint8_t> data) {
  return ComputeHash(HashAlg::Sha512, data);
}

std::vector<std::uint8_t> HmacSha512(std::span<const std::uint8_t> key, std::span<const std::uint8_t> msg) {
  const mbedtls_md_info_t* info = mbedtls_md_info_from_type(MBEDTLS_MD_SHA512);
  std::vector<std::uint8_t> out(mbedtls_md_get_size(info), 0);
  if (mbedtls_md_hmac(info, key.data(), key.size(), msg.data(), msg.size(), out.data()) != 0) return {};
  return out;
}

class AesCipher {
public:
  ~AesCipher() {
    if (!key_.empty()) mbedtls_platform_zeroize(key_.data(), key_.size());
  }

  bool Init(std::span<const std::uint8_t> key) {
    if (key.size() != 16 && key.size() != 24 && key.size() != 32) return false;
    key_.assign(key.begin(), key.end());
    return true;
  }

  void EncryptCbc(std::span<const std::uint8_t> in, std::span<const std::uint8_t> iv,
                  std::vector<std::uint8_t>& out) const {
    const std::size_t padded = ((in.size() + 15) / 16) * 16;
    std::vector<std::uint8_t> src(padded, 0);
    if (!in.empty()) std::memcpy(src.data(), in.data(), in.size());
    out.assign(padded, 0);
    if (padded == 0) return;

    mbedtls_aes_context ctx;
    mbedtls_aes_init(&ctx);
    unsigned char iv_buf[16];
    std::memcpy(iv_buf, iv.data(), 16);
    if (mbedtls_aes_setkey_enc(&ctx, key_.data(), static_cast<unsigned int>(key_.size() * 8)) == 0) {
      mbedtls_aes_crypt_cbc(&ctx, MBEDTLS_AES_ENCRYPT, padded, iv_buf, src.data(), out.data());
    }
    mbedtls_aes_free(&ctx);
    mbedtls_platform_zeroize(iv_buf, sizeof(iv_buf));
    if (!src.empty()) mbedtls_platform_zeroize(src.data(), src.size());
  }

  void DecryptCbc(std::span<const std::uint8_t> in, std::span<const std::uint8_t> iv,
                  std::vector<std::uint8_t>& out) const {
    const std::size_t n = in.size() & ~std::size_t{15};
    out.assign(n, 0);
    if (n == 0) return;

    mbedtls_aes_context ctx;
    mbedtls_aes_init(&ctx);
    unsigned char iv_buf[16];
    std::memcpy(iv_buf, iv.data(), 16);
    if (mbedtls_aes_setkey_dec(&ctx, key_.data(), static_cast<unsigned int>(key_.size() * 8)) == 0) {
      mbedtls_aes_crypt_cbc(&ctx, MBEDTLS_AES_DECRYPT, n, iv_buf, in.data(), out.data());
    }
    mbedtls_aes_free(&ctx);
    mbedtls_platform_zeroize(iv_buf, sizeof(iv_buf));
  }

  void EncryptEcb(std::span<const std::uint8_t> in, std::vector<std::uint8_t>& out) const {
    const std::size_t padded = ((in.size() + 15) / 16) * 16;
    std::vector<std::uint8_t> src(padded, 0);
    if (!in.empty()) std::memcpy(src.data(), in.data(), in.size());
    out.assign(padded, 0);
    if (padded == 0) return;

    mbedtls_aes_context ctx;
    mbedtls_aes_init(&ctx);
    if (mbedtls_aes_setkey_enc(&ctx, key_.data(), static_cast<unsigned int>(key_.size() * 8)) == 0) {
      for (std::size_t off = 0; off < padded; off += 16) {
        mbedtls_aes_crypt_ecb(&ctx, MBEDTLS_AES_ENCRYPT, src.data() + off, out.data() + off);
      }
    }
    mbedtls_aes_free(&ctx);
    if (!src.empty()) mbedtls_platform_zeroize(src.data(), src.size());
  }

  void DecryptEcb(std::span<const std::uint8_t> in, std::vector<std::uint8_t>& out) const {
    const std::size_t n = in.size() & ~std::size_t{15};
    out.assign(n, 0);
    if (n == 0) return;

    mbedtls_aes_context ctx;
    mbedtls_aes_init(&ctx);
    if (mbedtls_aes_setkey_dec(&ctx, key_.data(), static_cast<unsigned int>(key_.size() * 8)) == 0) {
      for (std::size_t off = 0; off < n; off += 16) {
        mbedtls_aes_crypt_ecb(&ctx, MBEDTLS_AES_DECRYPT, in.data() + off, out.data() + off);
      }
    }
    mbedtls_aes_free(&ctx);
  }

private:
  std::vector<std::uint8_t> key_;
};

// ============================================================================
// OLE2 Compound File Binary Format (CFBF v3) Minimal Reader & Writer
// ============================================================================

constexpr std::uint32_t kEndOfChain = 0xFFFFFFFEU;
constexpr std::uint32_t kFreeSect = 0xFFFFFFFFU;
constexpr std::uint32_t kFatSect = 0xFFFFFFFDU;
constexpr std::uint32_t kDifatSect = 0xFFFFFFFCU;

bool ReadCfbfStreams(std::span<const std::uint8_t> raw,
                     std::unordered_map<std::string, std::vector<std::uint8_t>>& streams) {
  static constexpr std::uint8_t kSig[8] = {0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1};
  if (raw.size() < 512 || std::memcmp(raw.data(), kSig, 8) != 0) return false;
  const std::uint16_t sec_shift = Le16(raw.data() + 30);
  if (sec_shift != 9 && sec_shift != 12) return false;
  const std::size_t sec_size = std::size_t{1} << sec_shift;
  if (raw.size() < sec_size) return false;
  const std::uint32_t first_dir = Le32(raw.data() + 48);
  const std::uint32_t mini_cutoff = Le32(raw.data() + 56);
  const std::uint32_t first_minifat = Le32(raw.data() + 60);
  const std::uint32_t first_difat = Le32(raw.data() + 68);
  const std::uint32_t num_difat = Le32(raw.data() + 72);

  auto sector_ptr = [&](std::uint32_t sec) -> const std::uint8_t* {
    const std::size_t off = (static_cast<std::size_t>(sec) + 1) * sec_size;
    return (off + sec_size <= raw.size()) ? (raw.data() + off) : nullptr;
  };

  // Collect FAT sector numbers from header DIFAT (109 entries) + chained DIFAT sectors
  std::vector<std::uint32_t> fat_sectors;
  for (std::size_t i = 0; i < 109; ++i) {
    const std::uint32_t s = Le32(raw.data() + 76 + i * 4);
    if (s == kFreeSect || s == kEndOfChain) break;
    fat_sectors.push_back(s);
  }
  const std::size_t max_sectors = (raw.size() / sec_size) + 1;
  std::uint32_t cur_difat = first_difat;
  std::vector<bool> visited_difat(std::min<std::size_t>(max_sectors, 1'000'000), false);
  for (std::uint32_t d = 0; d < num_difat && cur_difat < 0xFFFFFFFAU && d < visited_difat.size(); ++d) {
    if (cur_difat >= visited_difat.size() || visited_difat[cur_difat]) break;
    visited_difat[cur_difat] = true;
    const std::uint8_t* p = sector_ptr(cur_difat);
    if (!p) break;
    const std::size_t per_sec = sec_size / 4 - 1;
    for (std::size_t i = 0; i < per_sec; ++i) {
      const std::uint32_t s = Le32(p + i * 4);
      if (s == kFreeSect || s == kEndOfChain) break;
      fat_sectors.push_back(s);
    }
    cur_difat = Le32(p + per_sec * 4);
  }

  std::vector<std::uint32_t> fat;
  for (std::uint32_t fs : fat_sectors) {
    const std::uint8_t* p = sector_ptr(fs);
    if (!p) continue;
    for (std::size_t i = 0; i < sec_size; i += 4) fat.push_back(Le32(p + i));
  }

  auto read_chain = [&](std::uint32_t start, std::size_t max_bytes) -> std::vector<std::uint8_t> {
    std::vector<std::uint8_t> out;
    const std::size_t hard_cap = (max_bytes > 0) ? std::min<std::size_t>(max_bytes, raw.size()) : raw.size();
    out.reserve(std::min<std::size_t>(hard_cap, 1024 * 1024));
    std::vector<bool> visited(fat.size(), false);
    std::uint32_t cur = start;
    while (cur < fat.size() && !visited[cur] && out.size() < hard_cap) {
      visited[cur] = true;
      const std::uint8_t* p = sector_ptr(cur);
      if (!p) break;
      out.insert(out.end(), p, p + sec_size);
      if (max_bytes > 0 && out.size() >= max_bytes) { out.resize(max_bytes); break; }
      const std::uint32_t next = fat[cur];
      if (next >= 0xFFFFFFFAU) break;
      cur = next;
    }
    if (max_bytes > 0 && out.size() > max_bytes) out.resize(max_bytes);
    return out;
  };

  const std::vector<std::uint8_t> dir_bytes = read_chain(first_dir, 0);
  if (dir_bytes.size() < 128) return false;

  // Root entry (index 0) provides the mini-stream container
  const std::uint32_t root_start = Le32(dir_bytes.data() + 116);
  const std::uint64_t root_size = (sec_shift == 12) ? Le64(dir_bytes.data() + 120)
                                                    : static_cast<std::uint64_t>(Le32(dir_bytes.data() + 120));
  std::vector<std::uint8_t> mini_stream;
  std::vector<std::uint32_t> minifat;
  if (root_size > 0 && root_start < 0xFFFFFFFAU) {
    mini_stream = read_chain(root_start, static_cast<std::size_t>(root_size));
    if (first_minifat < 0xFFFFFFFAU) {
      const auto mf_raw = read_chain(first_minifat, 0);
      for (std::size_t i = 0; i + 4 <= mf_raw.size(); i += 4) minifat.push_back(Le32(mf_raw.data() + i));
    }
  }

  for (std::size_t off = 128; off + 128 <= dir_bytes.size(); off += 128) {
    const std::uint8_t* ent = dir_bytes.data() + off;
    const std::uint8_t obj_type = ent[66];
    if (obj_type != 2) continue; // stream object
    const std::uint16_t name_bytes = std::min<std::uint16_t>(Le16(ent + 64), 64);
    std::string name;
    for (std::size_t i = 0; i + 2 <= name_bytes; i += 2) {
      const std::uint16_t ch = Le16(ent + i);
      if (ch == 0) break;
      if (ch < 128) name.push_back(static_cast<char>(ch));
    }
    const std::uint32_t start_sec = Le32(ent + 116);
    const std::uint64_t sz = (sec_shift == 12) ? Le64(ent + 120) : static_cast<std::uint64_t>(Le32(ent + 120));
    if (sz == 0) {
      streams[name] = {};
    } else if (sz < mini_cutoff && !mini_stream.empty() && !minifat.empty()) {
      std::vector<std::uint8_t> out;
      std::vector<bool> visited_mini(minifat.size(), false);
      std::uint32_t cur = start_sec;
      while (cur < minifat.size() && !visited_mini[cur] && out.size() < sz) {
        visited_mini[cur] = true;
        const std::size_t moff = static_cast<std::size_t>(cur) * 64;
        if (moff + 64 > mini_stream.size()) break;
        out.insert(out.end(), mini_stream.data() + moff, mini_stream.data() + moff + 64);
        const std::uint32_t next = minifat[cur];
        if (next >= 0xFFFFFFFAU) break;
        cur = next;
      }
      if (out.size() > sz) out.resize(static_cast<std::size_t>(sz));
      streams[name] = std::move(out);
    } else {
      streams[name] = read_chain(start_sec, static_cast<std::size_t>(std::min<std::uint64_t>(sz, raw.size())));
    }
  }
  return true;
}

// Writes a standards-compliant OLE2 CFBF container (v3 512B sectors with full multi-sector DIFAT chaining,
// automatically upgrading to v4 4096B sectors for >2 GiB packages).
Bytes WriteCfbfEncryptedContainer(std::span<const std::uint8_t> enc_info,
                                  std::span<const std::uint8_t> enc_pkg) {
  const bool use_v4 = (enc_pkg.size() > 0x7FFFFFFFULL);
  const std::uint16_t sec_shift = use_v4 ? 12 : 9;
  const std::size_t sec_size = std::size_t{1} << sec_shift;
  const std::uint32_t entries_per_fat = static_cast<std::uint32_t>(sec_size / 4);
  const std::uint32_t difat_per_sec = entries_per_fat - 1;

  const std::uint32_t info_secs = static_cast<std::uint32_t>(std::max<std::size_t>(1, (enc_info.size() + sec_size - 1) / sec_size));
  const std::uint32_t pkg_secs = static_cast<std::uint32_t>(std::max<std::size_t>(1, (enc_pkg.size() + sec_size - 1) / sec_size));
  const std::uint32_t dir_sec = 0;
  const std::uint32_t info_start = 1;
  const std::uint32_t pkg_start = info_start + info_secs;
  const std::uint32_t data_secs = pkg_start + pkg_secs;

  // Solve fixed point for FAT sectors + chained DIFAT sectors (supporting arbitrarily large payloads)
  std::uint32_t fat_secs = 1;
  std::uint32_t difat_secs = 0;
  for (;;) {
    const std::uint32_t total = data_secs + fat_secs + difat_secs;
    const std::uint32_t need_fat = (total + entries_per_fat - 1) / entries_per_fat;
    const std::uint32_t need_difat =
        (need_fat > 109) ? ((need_fat - 109 + difat_per_sec - 1) / difat_per_sec) : 0;
    if (need_fat == fat_secs && need_difat == difat_secs) break;
    fat_secs = need_fat;
    difat_secs = need_difat;
  }
  const std::uint32_t fat_start = data_secs;
  const std::uint32_t difat_start = fat_start + fat_secs;
  const std::uint32_t total_secs = difat_start + difat_secs;

  std::vector<std::uint8_t> file((static_cast<std::size_t>(total_secs) + 1) * sec_size, 0);
  auto sec_at = [&](std::uint32_t s) -> std::uint8_t* {
    return file.data() + (static_cast<std::size_t>(s) + 1) * sec_size;
  };

  // Header (sector -1)
  static constexpr std::uint8_t kSig[8] = {0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1};
  std::memcpy(file.data(), kSig, 8);
  PutLe16(file.data() + 24, 0x003E);           // minor version
  PutLe16(file.data() + 26, use_v4 ? 4 : 3);   // major version 3 or 4
  PutLe16(file.data() + 28, 0xFFFE);           // little-endian BOM
  PutLe16(file.data() + 30, sec_shift);        // sector shift (9=512B, 12=4096B)
  PutLe16(file.data() + 32, 6);                // mini-sector shift = 64
  PutLe32(file.data() + 40, use_v4 ? 1 : 0);   // number of directory sectors (required in v4, 0 in v3)
  PutLe32(file.data() + 44, fat_secs);
  PutLe32(file.data() + 48, dir_sec);
  PutLe32(file.data() + 56, 0);                // mini-stream cutoff = 0 (all streams in regular FAT)
  PutLe32(file.data() + 60, kEndOfChain);      // no mini-FAT
  PutLe32(file.data() + 64, 0);
  PutLe32(file.data() + 68, difat_secs > 0 ? difat_start : kEndOfChain);
  PutLe32(file.data() + 72, difat_secs);
  for (std::size_t i = 0; i < 109; ++i) {
    PutLe32(file.data() + 76 + i * 4, (i < fat_secs) ? (fat_start + static_cast<std::uint32_t>(i)) : kFreeSect);
  }

  // Write chained DIFAT sectors for FAT sector indices >= 109
  for (std::uint32_t d = 0; d < difat_secs; ++d) {
    std::uint8_t* dp = sec_at(difat_start + d);
    const std::uint32_t base_fat_idx = 109 + d * difat_per_sec;
    for (std::uint32_t slot = 0; slot < difat_per_sec; ++slot) {
      const std::uint32_t fidx = base_fat_idx + slot;
      PutLe32(dp + slot * 4, (fidx < fat_secs) ? (fat_start + fidx) : kFreeSect);
    }
    const std::uint32_t next_difat = (d + 1 < difat_secs) ? (difat_start + d + 1) : kEndOfChain;
    PutLe32(dp + difat_per_sec * 4, next_difat);
  }

  // Directory sector (Root Entry + EncryptionInfo + EncryptedPackage)
  auto write_dir_entry = [&](std::size_t idx, std::string_view ascii_name, std::uint8_t type,
                             std::uint32_t left, std::uint32_t right, std::uint32_t child,
                             std::uint32_t start_s, std::uint64_t size_b) {
    std::uint8_t* d = sec_at(dir_sec) + idx * 128;
    for (std::size_t i = 0; i < ascii_name.size(); ++i) PutLe16(d + i * 2, static_cast<std::uint16_t>(ascii_name[i]));
    PutLe16(d + ascii_name.size() * 2, 0);
    PutLe16(d + 64, static_cast<std::uint16_t>((ascii_name.size() + 1) * 2));
    d[66] = type;
    d[67] = (idx == 2) ? 0 : 1; // valid CFBF red-black tree (root=black, node1=black, right child node2=red)
    PutLe32(d + 68, left);
    PutLe32(d + 72, right);
    PutLe32(d + 76, child);
    PutLe32(d + 116, start_s);
    if (use_v4) PutLe64(d + 120, size_b);
    else PutLe32(d + 120, static_cast<std::uint32_t>(size_b));
  };
  write_dir_entry(0, "Root Entry", 5, kFreeSect, kFreeSect, 1, kEndOfChain, 0);
  write_dir_entry(1, "EncryptionInfo", 2, kFreeSect, 2, kFreeSect, info_start, enc_info.size());
  write_dir_entry(2, "EncryptedPackage", 2, kFreeSect, kFreeSect, kFreeSect, pkg_start, enc_pkg.size());

  if (!enc_info.empty()) std::memcpy(sec_at(info_start), enc_info.data(), enc_info.size());
  if (!enc_pkg.empty()) std::memcpy(sec_at(pkg_start), enc_pkg.data(), enc_pkg.size());

  // Build FAT table
  std::vector<std::uint32_t> fat(static_cast<std::size_t>(fat_secs) * entries_per_fat, kFreeSect);
  fat[dir_sec] = kEndOfChain;
  for (std::uint32_t i = 0; i < info_secs; ++i) {
    fat[info_start + i] = (i + 1 < info_secs) ? (info_start + i + 1) : kEndOfChain;
  }
  for (std::uint32_t i = 0; i < pkg_secs; ++i) {
    fat[pkg_start + i] = (i + 1 < pkg_secs) ? (pkg_start + i + 1) : kEndOfChain;
  }
  for (std::uint32_t i = 0; i < fat_secs; ++i) {
    fat[fat_start + i] = kFatSect;
  }
  for (std::uint32_t i = 0; i < difat_secs; ++i) {
    fat[difat_start + i] = kDifatSect;
  }
  for (std::uint32_t f = 0; f < fat_secs; ++f) {
    std::uint8_t* p = sec_at(fat_start + f);
    for (std::uint32_t j = 0; j < entries_per_fat; ++j) PutLe32(p + j * 4, fat[static_cast<std::size_t>(f) * entries_per_fat + j]);
  }

  Bytes out(file.size());
  std::memcpy(out.data(), file.data(), file.size());
  return out;
}

// ============================================================================
// [MS-OFFCRYPTO] Agile Key Derivation
// ============================================================================

std::vector<std::uint8_t> AdjustKeySize(std::vector<std::uint8_t> h, std::size_t target_len) {
  if (h.size() > target_len) h.resize(target_len);
  else if (h.size() < target_len) h.resize(target_len, 0x36);
  return h;
}

std::vector<std::uint8_t> DeriveAgileBaseHash(std::string_view password,
                                              std::span<const std::uint8_t> salt,
                                              std::uint32_t spin_count, HashAlg alg) {
  const auto pw16 = Utf8ToUtf16LeBytes(password);
  std::vector<std::uint8_t> buf;
  buf.reserve(salt.size() + pw16.size());
  buf.insert(buf.end(), salt.begin(), salt.end());
  buf.insert(buf.end(), pw16.begin(), pw16.end());
  std::vector<std::uint8_t> h = ComputeHash(alg, buf);

  std::vector<std::uint8_t> iter_buf(4 + h.size());
  for (std::uint32_t i = 0; i < spin_count; ++i) {
    PutLe32(iter_buf.data(), i);
    std::memcpy(iter_buf.data() + 4, h.data(), h.size());
    h = ComputeHash(alg, iter_buf);
  }
  return h;
}

std::vector<std::uint8_t> DeriveAgileBlockKey(std::span<const std::uint8_t> base_h,
                                              std::span<const std::uint8_t> block_key,
                                              std::size_t key_bytes, HashAlg alg) {
  std::vector<std::uint8_t> buf(base_h.size() + block_key.size());
  std::memcpy(buf.data(), base_h.data(), base_h.size());
  std::memcpy(buf.data() + base_h.size(), block_key.data(), block_key.size());
  return AdjustKeySize(ComputeHash(alg, buf), key_bytes);
}

std::vector<std::uint8_t> DeriveSegmentIv(std::span<const std::uint8_t> key_data_salt,
                                          std::uint32_t seg_index, std::size_t block_size, HashAlg alg) {
  std::vector<std::uint8_t> buf(key_data_salt.size() + 4);
  std::memcpy(buf.data(), key_data_salt.data(), key_data_salt.size());
  PutLe32(buf.data() + key_data_salt.size(), seg_index);
  return AdjustKeySize(ComputeHash(alg, buf), block_size);
}

static constexpr std::array<std::uint8_t, 8> kBlockVerifierInput = {0xFE, 0xA7, 0xD2, 0x76, 0x3B, 0x4B, 0x9E, 0x79};
static constexpr std::array<std::uint8_t, 8> kBlockVerifierValue = {0xD7, 0xAA, 0x0F, 0x6D, 0x30, 0x61, 0x34, 0x4E};
static constexpr std::array<std::uint8_t, 8> kBlockEncryptedKey  = {0x14, 0x6E, 0x0B, 0xE7, 0xAB, 0xAC, 0xD0, 0xD6};
static constexpr std::array<std::uint8_t, 8> kBlockHmacKey       = {0x5F, 0xB2, 0xAD, 0x01, 0x0C, 0xB9, 0xE1, 0xF6};
static constexpr std::array<std::uint8_t, 8> kBlockHmacValue     = {0xA0, 0x67, 0x7F, 0x02, 0xB2, 0x2C, 0x84, 0x33};

std::vector<std::uint8_t> RandomBytes(std::size_t n) {
  std::vector<std::uint8_t> out(n, 0);
  if (n == 0) return out;
  mbedtls_entropy_context entropy;
  mbedtls_ctr_drbg_context ctr_drbg;
  mbedtls_entropy_init(&entropy);
  mbedtls_ctr_drbg_init(&ctr_drbg);
  static constexpr unsigned char kPers[] = "huxerui_office_ooxml_crypto";
  bool ok = (mbedtls_ctr_drbg_seed(&ctr_drbg, mbedtls_entropy_func, &entropy, kPers, sizeof(kPers) - 1) == 0 &&
             mbedtls_ctr_drbg_random(&ctr_drbg, out.data(), out.size()) == 0);
  mbedtls_ctr_drbg_free(&ctr_drbg);
  mbedtls_entropy_free(&entropy);
  if (!ok) {
    std::random_device rd;
    for (std::size_t i = 0; i < n; ++i) out[i] = static_cast<std::uint8_t>(rd() & 0xFFu);
  }
  return out;
}

bool TryParseHashAlg(std::string_view name, HashAlg& out) {
  if (name == "SHA1") { out = HashAlg::Sha1; return true; }
  if (name == "SHA256") { out = HashAlg::Sha256; return true; }
  if (name == "SHA512") { out = HashAlg::Sha512; return true; }
  return false;
}

std::vector<std::uint8_t> ComputeHmac(HashAlg alg, std::span<const std::uint8_t> key,
                                      std::span<const std::uint8_t> data) {
  const mbedtls_md_type_t md_type =
      (alg == HashAlg::Sha1) ? MBEDTLS_MD_SHA1 : (alg == HashAlg::Sha256 ? MBEDTLS_MD_SHA256 : MBEDTLS_MD_SHA512);
  const mbedtls_md_info_t* info = mbedtls_md_info_from_type(md_type);
  if (!info) return {};
  std::vector<std::uint8_t> out(mbedtls_md_get_size(info), 0);
  mbedtls_md_hmac(info, key.data(), key.size(), data.data(), data.size(), out.data());
  return out;
}

// MS-OFFCRYPTO 2.3.4.7 Standard Encryption AES key derivation (50,000 SHA-1 spins + CryptDeriveKey).
std::vector<std::uint8_t> DeriveStandardAesKey(std::string_view password,
                                               std::span<const std::uint8_t> salt,
                                               std::size_t key_bytes) {
  const auto pw16 = Utf8ToUtf16LeBytes(password);
  std::vector<std::uint8_t> init_buf;
  init_buf.reserve(salt.size() + pw16.size());
  init_buf.insert(init_buf.end(), salt.begin(), salt.end());
  init_buf.insert(init_buf.end(), pw16.begin(), pw16.end());
  std::vector<std::uint8_t> h = ComputeHash(HashAlg::Sha1, init_buf);

  std::vector<std::uint8_t> iter_buf(4 + h.size());
  for (std::uint32_t i = 0; i < 50000; ++i) {
    PutLe32(iter_buf.data(), i);
    std::memcpy(iter_buf.data() + 4, h.data(), h.size());
    h = ComputeHash(HashAlg::Sha1, iter_buf);
  }

  std::vector<std::uint8_t> final_buf(h.size() + 4);
  std::memcpy(final_buf.data(), h.data(), h.size());
  PutLe32(final_buf.data() + h.size(), 0);
  const auto h_final = ComputeHash(HashAlg::Sha1, final_buf);

  std::array<std::uint8_t, 64> buf1{};
  std::array<std::uint8_t, 64> buf2{};
  buf1.fill(0x36);
  buf2.fill(0x5C);
  for (std::size_t i = 0; i < std::min<std::size_t>(h_final.size(), 64); ++i) {
    buf1[i] ^= h_final[i];
    buf2[i] ^= h_final[i];
  }
  const auto x1 = ComputeHash(HashAlg::Sha1, buf1);
  const auto x2 = ComputeHash(HashAlg::Sha1, buf2);
  std::vector<std::uint8_t> x3;
  x3.reserve(x1.size() + x2.size());
  x3.insert(x3.end(), x1.begin(), x1.end());
  x3.insert(x3.end(), x2.begin(), x2.end());
  if (x3.size() < key_bytes) return {};
  x3.resize(key_bytes);
  return x3;
}

OfficeResult<Bytes> DecryptStandardOoxmlPackage(const std::vector<std::uint8_t>& info,
                                                const std::vector<std::uint8_t>& pkg,
                                                std::string_view password) {
  if (info.size() < 12) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Truncated Standard EncryptionInfo header", {}, std::nullopt});
  }
  const std::uint32_t hdr_flags = Le32(info.data() + 4);
  const std::uint32_t hdr_size = Le32(info.data() + 8);
  if ((hdr_flags & 0x10U) != 0) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "External encryption providers are not supported", {}, std::nullopt});
  }
  if (hdr_size < 32 || 12 + static_cast<std::size_t>(hdr_size) + 72 > info.size()) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Malformed Standard EncryptionInfo header or verifier", {}, std::nullopt});
  }

  const std::uint8_t* hdr = info.data() + 12;
  const std::uint32_t inner_flags = Le32(hdr + 0);
  const std::uint32_t alg_id = Le32(hdr + 8);
  const std::uint32_t alg_hash = Le32(hdr + 12);
  const std::uint32_t key_bits_raw = Le32(hdr + 16);

  const bool is_aes = ((hdr_flags & 0x20U) != 0) || ((inner_flags & 0x20U) != 0) ||
                      alg_id == 0x0000660EU || alg_id == 0x0000660FU || alg_id == 0x00006610U;
  if (!is_aes) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Only AES Standard Encryption is supported", {}, std::nullopt});
  }
  if (alg_hash != 0 && alg_hash != 0x00008004U) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Unsupported Standard Encryption hash algorithm", {}, std::nullopt});
  }

  std::size_t key_bytes = 16;
  if (key_bits_raw == 128 || key_bits_raw == 192 || key_bits_raw == 256) {
    key_bytes = key_bits_raw / 8;
  } else if (alg_id == 0x0000660FU) {
    key_bytes = 24;
  } else if (alg_id == 0x00006610U) {
    key_bytes = 32;
  }

  const std::uint8_t* ver = info.data() + 12 + hdr_size;
  const std::uint32_t salt_size = Le32(ver + 0);
  if (salt_size != 16) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Unsupported Standard Encryption salt size", {}, std::nullopt});
  }
  const std::span<const std::uint8_t> salt(ver + 4, 16);
  const std::span<const std::uint8_t> enc_verifier(ver + 20, 16);
  const std::uint32_t verifier_hash_size = Le32(ver + 36);
  const std::span<const std::uint8_t> enc_verifier_hash(ver + 40, 32);

  const auto key = DeriveStandardAesKey(password, salt, key_bytes);
  AesCipher aes;
  if (key.empty() || !aes.Init(key)) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Failed deriving Standard Encryption AES key", {}, std::nullopt});
  }

  std::vector<std::uint8_t> dec_verifier, dec_verifier_hash;
  aes.DecryptEcb(enc_verifier, dec_verifier);
  aes.DecryptEcb(enc_verifier_hash, dec_verifier_hash);
  const auto expected_hash = ComputeHash(HashAlg::Sha1, dec_verifier);
  const std::size_t check_len = std::min<std::size_t>(
      verifier_hash_size == 0 ? 20 : verifier_hash_size,
      std::min<std::size_t>(expected_hash.size(), dec_verifier_hash.size()));
  if (check_len < 20 || std::memcmp(dec_verifier_hash.data(), expected_hash.data(), check_len) != 0) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Incorrect password for encrypted Office document", {}, std::nullopt});
  }

  const std::uint64_t orig_size = Le64(pkg.data());
  const std::size_t enc_body_size = pkg.size() - 8;
  if (orig_size > enc_body_size || orig_size > (256ULL << 20)) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Corrupted EncryptedPackage size header", {}, std::nullopt});
  }

  std::vector<std::uint8_t> dec_body;
  aes.DecryptEcb(std::span<const std::uint8_t>(pkg.data() + 8, enc_body_size), dec_body);
  if (dec_body.size() < orig_size) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Truncated Standard EncryptedPackage payload", {}, std::nullopt});
  }

  Bytes decrypted(static_cast<std::size_t>(orig_size));
  if (orig_size > 0) {
    std::memcpy(decrypted.data(), dec_body.data(), static_cast<std::size_t>(orig_size));
  }
  return OfficeResult<Bytes>::Success(std::move(decrypted));
}

} // namespace

OfficeResult<Bytes> EncryptOoxmlPackage(std::span<const std::byte> zip_bytes,
                                        std::string_view password) {
  if (password.empty()) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::InvalidArgument, "Encryption password cannot be empty", {}, std::nullopt});
  }
  constexpr std::uint32_t kSpinCount = 100000;
  constexpr std::size_t kKeyBytes = 32; // AES-256
  constexpr std::size_t kBlockSize = 16;

  const auto key_data_salt = RandomBytes(16);
  const auto key_enc_salt = RandomBytes(16);
  const auto secret_key = RandomBytes(kKeyBytes);
  const auto verifier_input = RandomBytes(16);
  const auto verifier_hash = Sha512(verifier_input);
  const auto hmac_key = RandomBytes(64);

  // 1. Encrypt EncryptedPackage (8-byte LE size + 4096-byte AES-256-CBC segments)
  AesCipher pkg_aes;
  pkg_aes.Init(secret_key);
  std::vector<std::uint8_t> enc_pkg(8);
  PutLe64(enc_pkg.data(), static_cast<std::uint64_t>(zip_bytes.size()));
  const auto* src = reinterpret_cast<const std::uint8_t*>(zip_bytes.data());
  std::uint32_t seg = 0;
  for (std::size_t off = 0; off < zip_bytes.size(); off += 4096, ++seg) {
    const std::size_t len = std::min<std::size_t>(4096, zip_bytes.size() - off);
    const auto iv = DeriveSegmentIv(key_data_salt, seg, kBlockSize, HashAlg::Sha512);
    std::vector<std::uint8_t> enc_seg;
    pkg_aes.EncryptCbc(std::span<const std::uint8_t>(src + off, len), iv, enc_seg);
    enc_pkg.insert(enc_pkg.end(), enc_seg.begin(), enc_seg.end());
  }

  // 2. Compute DataIntegrity encryptedHmacKey & encryptedHmacValue
  const auto hmac_val = HmacSha512(hmac_key, enc_pkg);
  auto iv_hk = AdjustKeySize(Sha512([&]() {
    std::vector<std::uint8_t> b(key_data_salt.begin(), key_data_salt.end());
    b.insert(b.end(), kBlockHmacKey.begin(), kBlockHmacKey.end());
    return b;
  }()), kBlockSize);
  auto iv_hv = AdjustKeySize(Sha512([&]() {
    std::vector<std::uint8_t> b(key_data_salt.begin(), key_data_salt.end());
    b.insert(b.end(), kBlockHmacValue.begin(), kBlockHmacValue.end());
    return b;
  }()), kBlockSize);
  std::vector<std::uint8_t> enc_hmac_key, enc_hmac_val;
  pkg_aes.EncryptCbc(hmac_key, iv_hk, enc_hmac_key);
  pkg_aes.EncryptCbc(hmac_val, iv_hv, enc_hmac_val);

  // 3. Derive Agile password keys & encrypt verifier + secretKey
  const auto base_h = DeriveAgileBaseHash(password, key_enc_salt, kSpinCount, HashAlg::Sha512);
  const auto k_vi = DeriveAgileBlockKey(base_h, kBlockVerifierInput, kKeyBytes, HashAlg::Sha512);
  const auto k_vv = DeriveAgileBlockKey(base_h, kBlockVerifierValue, kKeyBytes, HashAlg::Sha512);
  const auto k_ek = DeriveAgileBlockKey(base_h, kBlockEncryptedKey, kKeyBytes, HashAlg::Sha512);

  std::vector<std::uint8_t> enc_vi, enc_vv, enc_sk;
  AesCipher c1, c2, c3;
  c1.Init(k_vi); c1.EncryptCbc(verifier_input, key_enc_salt, enc_vi);
  c2.Init(k_vv); c2.EncryptCbc(verifier_hash, key_enc_salt, enc_vv);
  c3.Init(k_ek); c3.EncryptCbc(secret_key, key_enc_salt, enc_sk);

  // 4. Build EncryptionInfo stream (Agile 4.4 header + XML)
  std::ostringstream xml;
  xml << "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      << "<encryption xmlns=\"http://schemas.microsoft.com/office/2006/encryption\""
      << " xmlns:p=\"http://schemas.microsoft.com/office/2006/keyEncryptor/password\">"
      << "<keyData saltSize=\"16\" blockSize=\"16\" keyBits=\"256\" hashSize=\"64\""
      << " cipherAlgorithm=\"AES\" cipherChaining=\"ChainingModeCBC\" hashAlgorithm=\"SHA512\""
      << " saltValue=\"" << Base64Encode(key_data_salt) << "\"/>"
      << "<dataIntegrity encryptedHmacKey=\"" << Base64Encode(enc_hmac_key) << "\""
      << " encryptedHmacValue=\"" << Base64Encode(enc_hmac_val) << "\"/>"
      << "<keyEncryptors>"
      << "<keyEncryptor uri=\"http://schemas.microsoft.com/office/2006/keyEncryptor/password\">"
      << "<p:encryptedKey spinCount=\"" << kSpinCount << "\" saltSize=\"16\" blockSize=\"16\""
      << " keyBits=\"256\" hashSize=\"64\" cipherAlgorithm=\"AES\""
      << " cipherChaining=\"ChainingModeCBC\" hashAlgorithm=\"SHA512\""
      << " saltValue=\"" << Base64Encode(key_enc_salt) << "\""
      << " encryptedVerifierHashInput=\"" << Base64Encode(enc_vi) << "\""
      << " encryptedVerifierHashValue=\"" << Base64Encode(enc_vv) << "\""
      << " encryptedKeyValue=\"" << Base64Encode(enc_sk) << "\"/>"
      << "</keyEncryptor></keyEncryptors></encryption>";
  const std::string xml_s = xml.str();

  std::vector<std::uint8_t> enc_info(8 + xml_s.size());
  PutLe16(enc_info.data() + 0, 4);      // versionMajor = 4
  PutLe16(enc_info.data() + 2, 4);      // versionMinor = 4
  PutLe32(enc_info.data() + 4, 0x40U);  // fAgile = 0x40
  std::memcpy(enc_info.data() + 8, xml_s.data(), xml_s.size());

  return OfficeResult<Bytes>::Success(WriteCfbfEncryptedContainer(enc_info, enc_pkg));
}

OfficeResult<Bytes> EncryptOoxmlPackageStandard(std::span<const std::byte> zip_bytes,
                                                std::string_view password,
                                                std::uint32_t key_bits) {
  if (password.empty()) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::InvalidArgument, "Encryption password cannot be empty", {}, std::nullopt});
  }
  if (key_bits != 128 && key_bits != 192 && key_bits != 256) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::InvalidArgument, "Standard Encryption key_bits must be 128, 192, or 256", {}, std::nullopt});
  }
  const std::size_t key_bytes = key_bits / 8;
  const std::uint32_t alg_id = (key_bits == 256) ? 0x00006610U : ((key_bits == 192) ? 0x0000660FU : 0x0000660EU);

  const auto salt = RandomBytes(16);
  const auto verifier = RandomBytes(16);
  const auto verifier_hash = ComputeHash(HashAlg::Sha1, verifier);
  const auto key = DeriveStandardAesKey(password, salt, key_bytes);

  AesCipher aes;
  if (!aes.Init(key)) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::SerializationError, "Failed initializing Standard Encryption AES key", {}, std::nullopt});
  }

  std::vector<std::uint8_t> enc_verifier, enc_verifier_hash, enc_body;
  aes.EncryptEcb(verifier, enc_verifier);
  aes.EncryptEcb(verifier_hash, enc_verifier_hash);
  const std::span<const std::uint8_t> src_zip(
      reinterpret_cast<const std::uint8_t*>(zip_bytes.data()), zip_bytes.size());
  aes.EncryptEcb(src_zip, enc_body);

  std::vector<std::uint8_t> enc_pkg(8 + enc_body.size());
  PutLe64(enc_pkg.data(), static_cast<std::uint64_t>(zip_bytes.size()));
  if (!enc_body.empty()) std::memcpy(enc_pkg.data() + 8, enc_body.data(), enc_body.size());

  auto csp_name = Utf8ToUtf16LeBytes("Microsoft Enhanced RSA and AES Cryptographic Provider");
  csp_name.push_back(0);
  csp_name.push_back(0);
  const std::uint32_t hdr_size = static_cast<std::uint32_t>(32 + csp_name.size());

  std::vector<std::uint8_t> enc_info(12 + hdr_size + 72, 0);
  PutLe16(enc_info.data() + 0, 4);      // versionMajor = 4 (Office 2007 SP2 / WPS)
  PutLe16(enc_info.data() + 2, 2);      // versionMinor = 2 (Standard Encryption)
  PutLe32(enc_info.data() + 4, 0x24U);  // fCryptoAPI | fAES
  PutLe32(enc_info.data() + 8, hdr_size);

  std::uint8_t* hdr = enc_info.data() + 12;
  PutLe32(hdr + 0, 0x24U);       // flags: fCryptoAPI | fAES
  PutLe32(hdr + 4, 0);           // sizeExtra
  PutLe32(hdr + 8, alg_id);      // CALG_AES_*
  PutLe32(hdr + 12, 0x00008004U);// CALG_SHA1
  PutLe32(hdr + 16, key_bits);   // keySize
  PutLe32(hdr + 20, 0x00000018U);// PROV_RSA_AES
  std::memcpy(hdr + 32, csp_name.data(), csp_name.size());

  std::uint8_t* ver = enc_info.data() + 12 + hdr_size;
  PutLe32(ver + 0, 16);
  std::memcpy(ver + 4, salt.data(), 16);
  std::memcpy(ver + 20, enc_verifier.data(), 16);
  PutLe32(ver + 36, 20);
  std::memcpy(ver + 40, enc_verifier_hash.data(), 32);

  return OfficeResult<Bytes>::Success(WriteCfbfEncryptedContainer(enc_info, enc_pkg));
}

OfficeResult<Bytes> DecryptOoxmlPackage(std::span<const std::byte> ole2_bytes,
                                        std::string_view password) {
  if (password.empty()) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Password required to open encrypted Office document", {}, std::nullopt});
  }
  const std::span<const std::uint8_t> raw(
      reinterpret_cast<const std::uint8_t*>(ole2_bytes.data()), ole2_bytes.size());
  std::unordered_map<std::string, std::vector<std::uint8_t>> streams;
  if (!ReadCfbfStreams(raw, streams) || !streams.contains("EncryptionInfo") || !streams.contains("EncryptedPackage")) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Invalid or unsupported encrypted OLE2 container", {}, std::nullopt});
  }

  const auto& info = streams["EncryptionInfo"];
  const auto& pkg = streams["EncryptedPackage"];
  if (info.size() < 16 || pkg.size() < 24) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Truncated EncryptionInfo or EncryptedPackage stream", {}, std::nullopt});
  }

  const std::uint16_t ver_major = Le16(info.data());
  const std::uint16_t ver_minor = Le16(info.data() + 2);
  if (ver_minor == 2 && (ver_major == 2 || ver_major == 3 || ver_major == 4)) {
    return DecryptStandardOoxmlPackage(info, pkg, password);
  }
  if (ver_major != 4 || ver_minor != 4) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument,
         "Only ECMA-376 Agile (4.4) and Standard (2.2/3.2/4.2) Encryption are supported", {}, std::nullopt});
  }

  pugi::xml_document xdoc;
  if (!xdoc.load_buffer(info.data() + 8, info.size() - 8)) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Malformed Agile EncryptionInfo XML", {}, std::nullopt});
  }
  const pugi::xml_node root = xdoc.document_element();
  const pugi::xml_node kd = FindChildLocal(root, "keyData");
  const pugi::xml_node ek = FindDescendantLocal(root, "encryptedKey");
  if (!kd || !ek) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Missing keyData or encryptedKey in EncryptionInfo", {}, std::nullopt});
  }

  const std::size_t kd_block = kd.attribute("blockSize").as_uint(16);
  const std::size_t kd_key_bytes = kd.attribute("keyBits").as_uint(256) / 8;
  const std::size_t kd_hash_size = kd.attribute("hashSize").as_uint(64);
  const std::string_view kd_cipher = kd.attribute("cipherAlgorithm").as_string("AES");
  const std::string_view kd_chain = kd.attribute("cipherChaining").as_string("ChainingModeCBC");
  HashAlg kd_hash = HashAlg::Sha512;
  const bool kd_hash_ok = TryParseHashAlg(kd.attribute("hashAlgorithm").as_string("SHA512"), kd_hash);
  const auto kd_salt = Base64Decode(kd.attribute("saltValue").as_string());

  const std::uint32_t spin_count = ek.attribute("spinCount").as_uint(100000);
  const std::size_t ek_key_bytes = ek.attribute("keyBits").as_uint(256) / 8;
  const std::size_t ek_hash_size = ek.attribute("hashSize").as_uint(64);
  const std::string_view ek_cipher = ek.attribute("cipherAlgorithm").as_string("AES");
  const std::string_view ek_chain = ek.attribute("cipherChaining").as_string("ChainingModeCBC");
  HashAlg ek_hash = HashAlg::Sha512;
  const bool ek_hash_ok = TryParseHashAlg(ek.attribute("hashAlgorithm").as_string("SHA512"), ek_hash);
  const auto ek_salt = Base64Decode(ek.attribute("saltValue").as_string());
  const auto enc_vi = Base64Decode(ek.attribute("encryptedVerifierHashInput").as_string());
  const auto enc_vv = Base64Decode(ek.attribute("encryptedVerifierHashValue").as_string());
  const auto enc_sk = Base64Decode(ek.attribute("encryptedKeyValue").as_string());

  const auto valid_aes_key_bytes = [](std::size_t b) { return b == 16 || b == 24 || b == 32; };
  if (kd_block != 16 || !valid_aes_key_bytes(kd_key_bytes) || !valid_aes_key_bytes(ek_key_bytes) ||
      kd_cipher != "AES" || kd_chain != "ChainingModeCBC" || !kd_hash_ok ||
      ek_cipher != "AES" || ek_chain != "ChainingModeCBC" || !ek_hash_ok ||
      kd_hash_size == 0 || kd_hash_size > 64 || ek_hash_size == 0 || ek_hash_size > 64 ||
      kd_salt.size() < 16 || ek_salt.size() < 16 || spin_count > 2'000'000) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Unsupported Agile encryption parameters", {}, std::nullopt});
  }

  auto base_h = DeriveAgileBaseHash(password, ek_salt, spin_count, ek_hash);
  auto k_vi = DeriveAgileBlockKey(base_h, kBlockVerifierInput, ek_key_bytes, ek_hash);
  auto k_vv = DeriveAgileBlockKey(base_h, kBlockVerifierValue, ek_key_bytes, ek_hash);
  auto k_ek = DeriveAgileBlockKey(base_h, kBlockEncryptedKey, ek_key_bytes, ek_hash);

  auto zeroize_vec = [](std::vector<std::uint8_t>& v) {
    if (!v.empty()) mbedtls_platform_zeroize(v.data(), v.size());
  };

  AesCipher c1, c2, c3;
  if (!c1.Init(k_vi) || !c2.Init(k_vv) || !c3.Init(k_ek)) {
    zeroize_vec(base_h); zeroize_vec(k_vi); zeroize_vec(k_vv); zeroize_vec(k_ek);
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Invalid cipher key length", {}, std::nullopt});
  }
  std::vector<std::uint8_t> dec_vi, dec_vv, secret_key;
  c1.DecryptCbc(enc_vi, ek_salt, dec_vi);
  c2.DecryptCbc(enc_vv, ek_salt, dec_vv);
  const std::size_t salt_sz = ek.attribute("saltSize").as_uint(16);
  if (dec_vi.size() > salt_sz) dec_vi.resize(salt_sz);
  const auto computed_vv = ComputeHash(ek_hash, dec_vi);
  if (dec_vv.size() < ek_hash_size || computed_vv.size() < ek_hash_size ||
      std::memcmp(dec_vv.data(), computed_vv.data(), ek_hash_size) != 0) {
    zeroize_vec(base_h); zeroize_vec(k_vi); zeroize_vec(k_vv); zeroize_vec(k_ek);
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Incorrect password for encrypted Office document", {}, std::nullopt});
  }

  c3.DecryptCbc(enc_sk, ek_salt, secret_key);
  zeroize_vec(base_h); zeroize_vec(k_vi); zeroize_vec(k_vv); zeroize_vec(k_ek);
  if (secret_key.size() < kd_key_bytes) {
    zeroize_vec(secret_key);
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Failed decrypting document master key", {}, std::nullopt});
  }
  secret_key.resize(kd_key_bytes);

  const std::uint64_t orig_size = Le64(pkg.data());
  const std::size_t enc_body_size = pkg.size() - 8;
  if (orig_size > enc_body_size || orig_size > (512ULL << 20)) {
    zeroize_vec(secret_key);
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Corrupted EncryptedPackage size header", {}, std::nullopt});
  }

  AesCipher pkg_aes;
  if (!pkg_aes.Init(secret_key)) {
    zeroize_vec(secret_key);
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::EncryptedDocument, "Failed initializing package AES cipher", {}, std::nullopt});
  }

  // Verify MS-OFFCRYPTO Agile <dataIntegrity> HMAC when present to detect ciphertext tampering
  if (const pugi::xml_node di = FindChildLocal(root, "dataIntegrity")) {
    const auto enc_hk = Base64Decode(di.attribute("encryptedHmacKey").as_string());
    const auto enc_hv = Base64Decode(di.attribute("encryptedHmacValue").as_string());
    if (!enc_hk.empty() && !enc_hv.empty()) {
      std::vector<std::uint8_t> b_hk(kd_salt.begin(), kd_salt.end());
      b_hk.insert(b_hk.end(), kBlockHmacKey.begin(), kBlockHmacKey.end());
      const auto iv_hk = AdjustKeySize(ComputeHash(kd_hash, b_hk), kd_block);
      std::vector<std::uint8_t> b_hv(kd_salt.begin(), kd_salt.end());
      b_hv.insert(b_hv.end(), kBlockHmacValue.begin(), kBlockHmacValue.end());
      const auto iv_hv = AdjustKeySize(ComputeHash(kd_hash, b_hv), kd_block);
      std::vector<std::uint8_t> dec_hk, dec_hv;
      pkg_aes.DecryptCbc(enc_hk, iv_hk, dec_hk);
      pkg_aes.DecryptCbc(enc_hv, iv_hv, dec_hv);
      if (dec_hk.size() > kd_hash_size) dec_hk.resize(kd_hash_size);
      const auto calc_hv = ComputeHmac(kd_hash, dec_hk, pkg);
      const bool hmac_ok = (dec_hv.size() >= kd_hash_size && calc_hv.size() >= kd_hash_size &&
                            std::memcmp(dec_hv.data(), calc_hv.data(), kd_hash_size) == 0);
      zeroize_vec(dec_hk);
      zeroize_vec(dec_hv);
      if (!hmac_ok) {
        zeroize_vec(secret_key);
        return OfficeResult<Bytes>::Failure(
            {OfficeErrorCode::EncryptedDocument, "Encrypted OOXML dataIntegrity HMAC verification failed",
             {}, std::nullopt});
      }
    }
  }

  Bytes decrypted(static_cast<std::size_t>(orig_size));
  std::size_t dst_off = 0;
  std::uint32_t seg = 0;
  for (std::size_t off = 8; off < pkg.size() && dst_off < orig_size; off += 4096, ++seg) {
    const std::size_t len = std::min<std::size_t>(4096, pkg.size() - off);
    const auto iv = DeriveSegmentIv(kd_salt, seg, kd_block, kd_hash);
    std::vector<std::uint8_t> dec_seg;
    pkg_aes.DecryptCbc(std::span<const std::uint8_t>(pkg.data() + off, len), iv, dec_seg);
    const std::size_t take = std::min<std::size_t>(dec_seg.size(), static_cast<std::size_t>(orig_size) - dst_off);
    if (take > 0) {
      std::memcpy(decrypted.data() + dst_off, dec_seg.data(), take);
      dst_off += take;
    }
  }
  zeroize_vec(secret_key);
  return OfficeResult<Bytes>::Success(std::move(decrypted));
}

} // namespace huxerui::office::internal
