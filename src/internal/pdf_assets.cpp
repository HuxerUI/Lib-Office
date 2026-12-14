#include "internal/pdf_assets.h"

#include <hb-subset.h>
#include <hb.h>
#include <zlib.h>

#define STB_IMAGE_IMPLEMENTATION
#define STBI_NO_STDIO
#define STBI_NO_HDR
#define STBI_NO_PIC
#define STBI_NO_PNM
#if defined(__clang__) || defined(__GNUC__)
#pragma GCC diagnostic push
#pragma GCC diagnostic ignored "-Wunused-function"
#pragma GCC diagnostic ignored "-Wsign-compare"
#endif
#include <stb_image.h>
#if defined(__clang__) || defined(__GNUC__)
#pragma GCC diagnostic pop
#endif

#include <algorithm>
#include <cmath>
#include <cstdio>
#include <cstring>
#include <fstream>
#include <sstream>

namespace huxerui::office::internal {

namespace {

inline std::uint16_t ReadU16BE(const std::uint8_t* p) {
  return static_cast<std::uint16_t>((static_cast<std::uint16_t>(p[0]) << 8) | p[1]);
}

inline std::int16_t ReadI16BE(const std::uint8_t* p) {
  return static_cast<std::int16_t>(ReadU16BE(p));
}

bool TryParseDirectJpegHeader(const std::uint8_t* data, std::size_t n,
                              std::uint32_t& out_w, std::uint32_t& out_h, int& out_components) {
  if (n < 24 || data[0] != 0xFF || data[1] != 0xD8) return false;
  std::size_t pos = 2;
  while (pos + 4 < n) {
    if (data[pos] != 0xFF) {
      ++pos;
      continue;
    }
    while (pos < n && data[pos] == 0xFF) ++pos;
    if (pos >= n) break;
    const std::uint8_t marker = data[pos++];
    if (marker == 0xD8 || marker == 0xD9 || marker == 0x01 || (marker >= 0xD0 && marker <= 0xD7)) continue;
    if (pos + 2 > n) break;
    const std::uint16_t seg_len = ReadU16BE(data + pos);
    if (seg_len < 2 || pos + seg_len > n) break;
    // Baseline / Extended / Progressive DCT (SOF0..SOF2) with 8-bit RGB or Grayscale can pass directly to /DCTDecode
    if ((marker == 0xC0 || marker == 0xC1 || marker == 0xC2) && seg_len >= 8) {
      const int bits = data[pos + 2];
      const std::uint32_t h = ReadU16BE(data + pos + 3);
      const std::uint32_t w = ReadU16BE(data + pos + 5);
      const int comps = data[pos + 7];
      if (bits == 8 && w > 0 && h > 0 && (comps == 1 || comps == 3)) {
        out_w = w;
        out_h = h;
        out_components = comps;
        return true;
      }
      return false;
    }
    pos += seg_len;
  }
  return false;
}

} // namespace

std::optional<std::string> FlateCompress(std::string_view input) {
  uLongf bound = compressBound(static_cast<uLong>(input.size()));
  std::string out(static_cast<std::size_t>(bound), '\0');
  const int rc = compress2(reinterpret_cast<Bytef*>(out.data()), &bound,
                           reinterpret_cast<const Bytef*>(input.data()),
                           static_cast<uLong>(input.size()), Z_DEFAULT_COMPRESSION);
  if (rc != Z_OK) return std::nullopt;
  out.resize(static_cast<std::size_t>(bound));
  return out;
}

std::optional<std::vector<std::uint8_t>> FlateDecompress(std::span<const std::uint8_t> input,
                                                         std::size_t expected_hint) {
  z_stream zs{};
  if (inflateInit(&zs) != Z_OK) return std::nullopt;
  zs.next_in = const_cast<Bytef*>(reinterpret_cast<const Bytef*>(input.data()));
  zs.avail_in = static_cast<uInt>(input.size());
  std::vector<std::uint8_t> out;
  out.reserve(expected_hint > 0 ? expected_hint : input.size() * 4);
  std::uint8_t chunk[16384];
  int rc = Z_OK;
  while (rc == Z_OK) {
    zs.next_out = chunk;
    zs.avail_out = sizeof(chunk);
    rc = inflate(&zs, Z_NO_FLUSH);
    const std::size_t have = sizeof(chunk) - zs.avail_out;
    if (have > 0) out.insert(out.end(), chunk, chunk + have);
    if (out.size() > 64U * 1024U * 1024U) {
      inflateEnd(&zs);
      return std::nullopt;
    }
  }
  inflateEnd(&zs);
  if (rc != Z_STREAM_END) return std::nullopt;
  return out;
}

std::optional<PdfImageAsset> DecodeImageForPdf(std::span<const std::byte> raw_bytes,
                                               std::string image_name) {
  if (raw_bytes.size() < 16 || raw_bytes.size() > 64U * 1024U * 1024U) return std::nullopt;
  const auto* data = reinterpret_cast<const std::uint8_t*>(raw_bytes.data());
  const std::size_t n = raw_bytes.size();

  // Fast path: standard 8-bit RGB or Grayscale JPEG embeds directly via /DCTDecode with zero recompression
  std::uint32_t jw = 0, jh = 0;
  int jcomps = 0;
  if (TryParseDirectJpegHeader(data, n, jw, jh, jcomps)) {
    PdfImageAsset img;
    img.name = std::move(image_name);
    img.width = jw;
    img.height = jh;
    img.bits_per_component = 8;
    img.color_space = (jcomps == 1) ? "/DeviceGray" : "/DeviceRGB";
    img.filter = "/DCTDecode";
    img.stream_data.assign(reinterpret_cast<const char*>(data), n);
    return img;
  }

  // General path via stb_image: handles PNG (8/16-bit, Adam7 interlaced, RGB/RGBA/Gray/GrayA/Palette),
  // CMYK/non-baseline JPEG, BMP, GIF, TGA, PSD.
  int w = 0, h = 0, src_channels = 0;
  if (!stbi_info_from_memory(data, static_cast<int>(n), &w, &h, &src_channels)) return std::nullopt;
  if (w <= 0 || h <= 0 || w > 16384 || h > 16384) return std::nullopt;

  const bool has_alpha = (src_channels == 2 || src_channels == 4);
  const bool is_gray = (src_channels == 1);
  const int req_channels = has_alpha ? 4 : (is_gray ? 1 : 3);

  stbi_uc* pixels = stbi_load_from_memory(data, static_cast<int>(n), &w, &h, &src_channels, req_channels);
  if (!pixels) return std::nullopt;

  const std::size_t pixel_count = static_cast<std::size_t>(w) * static_cast<std::size_t>(h);
  PdfImageAsset img;
  img.name = std::move(image_name);
  img.width = static_cast<std::uint32_t>(w);
  img.height = static_cast<std::uint32_t>(h);
  img.bits_per_component = 8;
  img.filter = "/FlateDecode";

  if (req_channels == 1) {
    img.color_space = "/DeviceGray";
    auto comp = FlateCompress(std::string_view(reinterpret_cast<const char*>(pixels), pixel_count));
    stbi_image_free(pixels);
    if (!comp) return std::nullopt;
    img.stream_data = std::move(*comp);
    return img;
  }

  if (req_channels == 3) {
    img.color_space = "/DeviceRGB";
    auto comp = FlateCompress(std::string_view(reinterpret_cast<const char*>(pixels), pixel_count * 3));
    stbi_image_free(pixels);
    if (!comp) return std::nullopt;
    img.stream_data = std::move(*comp);
    return img;
  }

  // RGBA -> separate /DeviceRGB + optional /SMask grayscale alpha (only when any pixel is non-opaque)
  std::string rgb(pixel_count * 3, '\0');
  std::string alpha(pixel_count, '\0');
  bool any_transparent = false;
  for (std::size_t i = 0; i < pixel_count; ++i) {
    rgb[i * 3 + 0] = static_cast<char>(pixels[i * 4 + 0]);
    rgb[i * 3 + 1] = static_cast<char>(pixels[i * 4 + 1]);
    rgb[i * 3 + 2] = static_cast<char>(pixels[i * 4 + 2]);
    const std::uint8_t a = pixels[i * 4 + 3];
    alpha[i] = static_cast<char>(a);
    if (a < 255) any_transparent = true;
  }
  stbi_image_free(pixels);

  auto comp_rgb = FlateCompress(rgb);
  if (!comp_rgb) return std::nullopt;
  img.color_space = "/DeviceRGB";
  img.stream_data = std::move(*comp_rgb);
  if (any_transparent) {
    if (auto comp_a = FlateCompress(alpha)) {
      img.smask_stream = std::move(*comp_a);
    }
  }
  return img;
}

// ============================================================================
// HarfBuzz (hb-subset) TrueType / TTC Font Subsetter for PDF CIDFontType2
// ============================================================================

PdfTrueTypeFont::~PdfTrueTypeFont() { Release(); }

PdfTrueTypeFont::PdfTrueTypeFont(PdfTrueTypeFont&& other) noexcept
    : owned_bytes_(std::move(other.owned_bytes_)),
      blob_(other.blob_),
      face_(other.face_),
      font_(other.font_),
      upem_(other.upem_),
      ascent_(other.ascent_),
      descent_(other.descent_),
      cap_height_(other.cap_height_),
      cp_to_gid_(std::move(other.cp_to_gid_)),
      used_gids_(std::move(other.used_gids_)) {
  std::memcpy(bbox_, other.bbox_, sizeof(bbox_));
  other.blob_ = nullptr;
  other.face_ = nullptr;
  other.font_ = nullptr;
}

PdfTrueTypeFont& PdfTrueTypeFont::operator=(PdfTrueTypeFont&& other) noexcept {
  if (this == &other) return *this;
  Release();
  owned_bytes_ = std::move(other.owned_bytes_);
  blob_ = other.blob_;
  face_ = other.face_;
  font_ = other.font_;
  upem_ = other.upem_;
  ascent_ = other.ascent_;
  descent_ = other.descent_;
  cap_height_ = other.cap_height_;
  std::memcpy(bbox_, other.bbox_, sizeof(bbox_));
  cp_to_gid_ = std::move(other.cp_to_gid_);
  used_gids_ = std::move(other.used_gids_);
  other.blob_ = nullptr;
  other.face_ = nullptr;
  other.font_ = nullptr;
  return *this;
}

void PdfTrueTypeFont::Release() noexcept {
  if (font_) {
    hb_font_destroy(font_);
    font_ = nullptr;
  }
  if (face_) {
    hb_face_destroy(face_);
    face_ = nullptr;
  }
  if (blob_) {
    hb_blob_destroy(blob_);
    blob_ = nullptr;
  }
  owned_bytes_.clear();
  cp_to_gid_.clear();
  used_gids_.clear();
}

bool PdfTrueTypeFont::Load(std::string_view preferred_path) {
  std::vector<std::string> candidates;
  if (!preferred_path.empty()) candidates.emplace_back(preferred_path);
#if defined(__APPLE__)
  candidates.emplace_back("/System/Library/Fonts/Supplemental/Arial Unicode.ttf");
  candidates.emplace_back("/Library/Fonts/Arial Unicode.ttf");
  candidates.emplace_back("/System/Library/Fonts/STHeiti Medium.ttc");
  candidates.emplace_back("/System/Library/Fonts/Supplemental/Songti.ttc");
#elif defined(_WIN32)
  candidates.emplace_back("C:\\Windows\\Fonts\\msyh.ttc");
  candidates.emplace_back("C:\\Windows\\Fonts\\simhei.ttf");
  candidates.emplace_back("C:\\Windows\\Fonts\\simsun.ttc");
  candidates.emplace_back("C:\\Windows\\Fonts\\arialuni.ttf");
#else
  candidates.emplace_back("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc");
  candidates.emplace_back("/usr/share/fonts/truetype/droid/DroidSansFallbackFull.ttf");
  candidates.emplace_back("/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc");
  candidates.emplace_back("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf");
#endif
  for (const auto& path : candidates) {
    if (LoadFromFile(path)) return true;
  }
  return false;
}

bool PdfTrueTypeFont::LoadLatin(bool bold, bool italic, bool mono, std::string_view preferred_path) {
  std::vector<std::string> candidates;
  if (!preferred_path.empty() && !bold && !italic && !mono) candidates.emplace_back(preferred_path);
#if defined(_WIN32)
  if (mono) {
    candidates.emplace_back("C:\\Windows\\Fonts\\consola.ttf");
    candidates.emplace_back("C:\\Windows\\Fonts\\cour.ttf");
  } else if (bold) {
    candidates.emplace_back("C:\\Windows\\Fonts\\arialbd.ttf");
    candidates.emplace_back("C:\\Windows\\Fonts\\segoeuib.ttf");
    candidates.emplace_back("C:\\Windows\\Fonts\\calibrib.ttf");
  } else if (italic) {
    candidates.emplace_back("C:\\Windows\\Fonts\\ariali.ttf");
    candidates.emplace_back("C:\\Windows\\Fonts\\segoeuii.ttf");
    candidates.emplace_back("C:\\Windows\\Fonts\\calibrii.ttf");
  } else {
    candidates.emplace_back("C:\\Windows\\Fonts\\arial.ttf");
    candidates.emplace_back("C:\\Windows\\Fonts\\segoeui.ttf");
    candidates.emplace_back("C:\\Windows\\Fonts\\calibri.ttf");
  }
#elif defined(__APPLE__)
  if (mono) {
    candidates.emplace_back("/System/Library/Fonts/Supplemental/Courier New.ttf");
    candidates.emplace_back("/System/Library/Fonts/Menlo.ttc");
  } else if (bold) {
    candidates.emplace_back("/System/Library/Fonts/Supplemental/Arial Bold.ttf");
  } else if (italic) {
    candidates.emplace_back("/System/Library/Fonts/Supplemental/Arial Italic.ttf");
  } else {
    candidates.emplace_back("/System/Library/Fonts/Supplemental/Arial.ttf");
  }
#else
  if (mono) {
    candidates.emplace_back("/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf");
    candidates.emplace_back("/usr/share/fonts/truetype/liberation/LiberationMono-Regular.ttf");
  } else if (bold) {
    candidates.emplace_back("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf");
    candidates.emplace_back("/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf");
  } else if (italic) {
    candidates.emplace_back("/usr/share/fonts/truetype/dejavu/DejaVuSans-Oblique.ttf");
    candidates.emplace_back("/usr/share/fonts/truetype/liberation/LiberationSans-Italic.ttf");
  } else {
    candidates.emplace_back("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf");
    candidates.emplace_back("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf");
  }
#endif
  for (const auto& path : candidates) {
    if (LoadFromFile(path)) return true;
  }
  return false;
}

bool PdfTrueTypeFont::LoadFromFile(const std::string& path) {
  std::ifstream ifs(path, std::ios::binary | std::ios::ate);
  if (!ifs) return false;
  const std::streamoff sz = ifs.tellg();
  if (sz < 64 || sz > 128LL * 1024LL * 1024LL) return false;
  std::vector<std::uint8_t> buf(static_cast<std::size_t>(sz));
  ifs.seekg(0, std::ios::beg);
  if (!ifs.read(reinterpret_cast<char*>(buf.data()), sz)) return false;
  return LoadFromBytes(buf, 0);
}

bool PdfTrueTypeFont::LoadFromBytes(std::span<const std::uint8_t> bytes, unsigned int face_index) {
  Release();
  if (bytes.size() < 64) return false;

  owned_bytes_.assign(bytes.begin(), bytes.end());
  blob_ = hb_blob_create(reinterpret_cast<const char*>(owned_bytes_.data()),
                         static_cast<unsigned int>(owned_bytes_.size()),
                         HB_MEMORY_MODE_READONLY, nullptr, nullptr);
  if (!blob_) {
    Release();
    return false;
  }
  face_ = hb_face_create(blob_, face_index);
  if (!face_ || hb_face_get_glyph_count(face_) == 0) {
    Release();
    return false;
  }
  // Ensure TrueType outline tables (glyf + loca) for PDF /CIDFontType2 /FontFile2 compatibility
  hb_blob_t* glyf = hb_face_reference_table(face_, HB_TAG('g', 'l', 'y', 'f'));
  const bool has_glyf = (glyf && hb_blob_get_length(glyf) > 0);
  if (glyf) hb_blob_destroy(glyf);
  if (!has_glyf) {
    Release();
    return false;
  }

  font_ = hb_font_create(face_);
  if (!font_) {
    Release();
    return false;
  }
  upem_ = std::max<unsigned int>(1, hb_face_get_upem(face_));
  hb_font_set_scale(font_, static_cast<int>(upem_), static_cast<int>(upem_));

  auto to_1000 = [&](int v) -> int {
    return static_cast<int>(std::llround(static_cast<double>(v) * 1000.0 / static_cast<double>(upem_)));
  };

  hb_font_extents_t ext{};
  if (hb_font_get_h_extents(font_, &ext)) {
    ascent_ = to_1000(ext.ascender);
    descent_ = to_1000(ext.descender);
    cap_height_ = std::max(500, static_cast<int>(ascent_ * 0.85));
  }

  // Extract exact FontBBox from 'head' table when available
  hb_blob_t* head = hb_face_reference_table(face_, HB_TAG('h', 'e', 'a', 'd'));
  if (head) {
    unsigned int hlen = 0;
    const auto* hp = reinterpret_cast<const std::uint8_t*>(hb_blob_get_data(head, &hlen));
    if (hp && hlen >= 44) {
      bbox_[0] = to_1000(ReadI16BE(hp + 36));
      bbox_[1] = to_1000(ReadI16BE(hp + 38));
      bbox_[2] = to_1000(ReadI16BE(hp + 40));
      bbox_[3] = to_1000(ReadI16BE(hp + 42));
    }
    hb_blob_destroy(head);
  }
  return true;
}

std::uint16_t PdfTrueTypeFont::LookupGid(std::uint32_t cp) const {
  if (!font_) return 0;
  hb_codepoint_t gid = 0;
  if (!hb_font_get_nominal_glyph(font_, cp, &gid)) return 0;
  return (gid <= 0xFFFFu) ? static_cast<std::uint16_t>(gid) : 0;
}

int PdfTrueTypeFont::AdvanceWidthUnits(std::uint16_t gid) const {
  if (!font_) return static_cast<int>(upem_);
  return static_cast<int>(hb_font_get_glyph_h_advance(font_, gid));
}

std::uint16_t PdfTrueTypeFont::MapCodepoint(std::uint32_t cp) {
  if (!Loaded()) return 0;
  if (auto it = cp_to_gid_.find(cp); it != cp_to_gid_.end()) return it->second;
  const std::uint16_t gid = LookupGid(cp);
  cp_to_gid_[cp] = gid;
  if (gid != 0 && used_gids_.find(gid) == used_gids_.end()) {
    used_gids_[gid] = cp;
  }
  return gid;
}

double PdfTrueTypeFont::AdvanceWidthPt(std::uint32_t cp, double font_pt) const {
  if (!Loaded()) return font_pt * (cp > 0xFF ? 0.95 : 0.54);
  const std::uint16_t gid = LookupGid(cp);
  const int adv = AdvanceWidthUnits(gid);
  return (static_cast<double>(adv) / static_cast<double>(upem_)) * font_pt;
}

double PdfTrueTypeFont::MeasureTextPt(std::string_view utf8, double font_pt) const {
  double w = 0.0;
  std::size_t pos = 0;
  while (pos < utf8.size()) {
    const std::uint32_t cp = DecodeNextCp(utf8, pos);
    w += AdvanceWidthPt(cp, font_pt);
  }
  return w;
}

std::string PdfTrueTypeFont::EncodeHexString(std::string_view utf8) {
  static constexpr char kHex[] = "0123456789ABCDEF";
  std::string out;
  out.reserve(utf8.size() * 4 + 2);
  out.push_back('<');
  std::size_t pos = 0;
  while (pos < utf8.size()) {
    const std::uint32_t cp = DecodeNextCp(utf8, pos);
    const std::uint16_t gid = MapCodepoint(cp);
    out.push_back(kHex[(gid >> 12) & 0xF]);
    out.push_back(kHex[(gid >> 8) & 0xF]);
    out.push_back(kHex[(gid >> 4) & 0xF]);
    out.push_back(kHex[gid & 0xF]);
  }
  out.push_back('>');
  return out;
}

std::optional<PdfTrueTypeFont::SubsetOutput> PdfTrueTypeFont::BuildSubset() const {
  if (!Loaded() || used_gids_.empty()) return std::nullopt;

  hb_subset_input_t* input = hb_subset_input_create_or_fail();
  if (!input) return std::nullopt;

  // Retain GIDs so Identity-H <GGGG> hex strings emitted during page streaming match the subset TTF 1:1
  hb_subset_input_set_flags(input, HB_SUBSET_FLAGS_RETAIN_GIDS | HB_SUBSET_FLAGS_NOTDEF_OUTLINE);

  hb_set_t* glyphs = hb_subset_input_glyph_set(input);
  hb_set_add(glyphs, 0);
  for (const auto& [gid, cp] : used_gids_) {
    hb_set_add(glyphs, gid);
    hb_set_add(hb_subset_input_unicode_set(input), cp);
  }

  hb_face_t* sub_face = hb_subset_or_fail(face_, input);
  hb_subset_input_destroy(input);
  if (!sub_face) return std::nullopt;

  hb_blob_t* sub_blob = hb_face_reference_blob(sub_face);
  hb_face_destroy(sub_face);
  if (!sub_blob) return std::nullopt;

  unsigned int sub_len = 0;
  const char* sub_ptr = hb_blob_get_data(sub_blob, &sub_len);
  if (!sub_ptr || sub_len == 0) {
    hb_blob_destroy(sub_blob);
    return std::nullopt;
  }

  SubsetOutput res;
  res.ttf_binary.assign(sub_ptr, sub_len);
  hb_blob_destroy(sub_blob);

  res.ascent = ascent_;
  res.descent = descent_;
  res.cap_height = cap_height_;
  std::memcpy(res.bbox, bbox_, sizeof(bbox_));

  auto to_1000 = [&](int v) -> int {
    return static_cast<int>(std::llround(static_cast<double>(v) * 1000.0 / static_cast<double>(upem_)));
  };

  // Build compact PDF /W widths array: [gid [w] ...]
  std::ostringstream ws;
  ws << "[";
  for (const auto& [gid, cp] : used_gids_) {
    (void)cp;
    ws << gid << " [" << to_1000(AdvanceWidthUnits(gid)) << "] ";
  }
  ws << "]";
  res.widths_array = ws.str();

  // Build PDF /ToUnicode CMap (chunked <= 100 entries per beginbfchar per PDF spec)
  std::ostringstream cm;
  cm << "/CIDInit /ProcSet findresource begin\n"
     << "12 dict begin\n"
     << "begincmap\n"
     << "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n"
     << "/CMapName /Adobe-Identity-UCS def\n"
     << "/CMapType 2 def\n"
     << "1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n";

  std::vector<std::pair<std::uint16_t, std::uint32_t>> entries(used_gids_.begin(), used_gids_.end());
  for (std::size_t off = 0; off < entries.size(); off += 100) {
    const std::size_t cnt = std::min<std::size_t>(100, entries.size() - off);
    cm << cnt << " beginbfchar\n";
    for (std::size_t i = 0; i < cnt; ++i) {
      const std::uint16_t gid = entries[off + i].first;
      const std::uint32_t cp = entries[off + i].second;
      char buf[40];
      if (cp <= 0xFFFFu) {
        std::snprintf(buf, sizeof(buf), "<%04X> <%04X>\n", gid, cp);
      } else {
        const std::uint32_t adj = cp - 0x10000u;
        const std::uint16_t hi = static_cast<std::uint16_t>(0xD800u + (adj >> 10));
        const std::uint16_t lo = static_cast<std::uint16_t>(0xDC00u + (adj & 0x3FFu));
        std::snprintf(buf, sizeof(buf), "<%04X> <%04X%04X>\n", gid, hi, lo);
      }
      cm << buf;
    }
    cm << "endbfchar\n";
  }
  cm << "endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n";
  res.tounicode_cmap = cm.str();

  return res;
}

std::uint32_t PdfTrueTypeFont::DecodeNextCp(std::string_view s, std::size_t& pos) {
  const unsigned char b0 = static_cast<unsigned char>(s[pos++]);
  if (b0 < 0x80u) return b0;
  if ((b0 & 0xE0u) == 0xC0u && pos < s.size()) {
    return ((b0 & 0x1Fu) << 6) | (static_cast<unsigned char>(s[pos++]) & 0x3Fu);
  }
  if ((b0 & 0xF0u) == 0xE0u && pos + 1 < s.size()) {
    const unsigned char b1 = static_cast<unsigned char>(s[pos++]);
    const unsigned char b2 = static_cast<unsigned char>(s[pos++]);
    return ((b0 & 0x0Fu) << 12) | ((b1 & 0x3Fu) << 6) | (b2 & 0x3Fu);
  }
  if ((b0 & 0xF8u) == 0xF0u && pos + 2 < s.size()) {
    const unsigned char b1 = static_cast<unsigned char>(s[pos++]);
    const unsigned char b2 = static_cast<unsigned char>(s[pos++]);
    const unsigned char b3 = static_cast<unsigned char>(s[pos++]);
    return ((b0 & 0x07u) << 18) | ((b1 & 0x3Fu) << 12) | ((b2 & 0x3Fu) << 6) | (b3 & 0x3Fu);
  }
  return '?';
}

} // namespace huxerui::office::internal
