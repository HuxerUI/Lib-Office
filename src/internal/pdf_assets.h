#pragma once

#include <cstddef>
#include <cstdint>
#include <map>
#include <optional>
#include <span>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

struct hb_blob_t;
struct hb_face_t;
struct hb_font_t;

namespace huxerui::office::internal {

std::optional<std::string> FlateCompress(std::string_view input);

std::optional<std::vector<std::uint8_t>> FlateDecompress(std::span<const std::uint8_t> input,
                                                         std::size_t expected_hint = 0);

// ============================================================================
// Embedded PDF Image XObject Decoder (stb_image + zero-reencode JPEG fast path)
// ============================================================================

struct PdfImageAsset {
  std::string name; // e.g. "Im1"
  std::uint32_t width = 0;
  std::uint32_t height = 0;
  int bits_per_component = 8;
  std::string color_space = "/DeviceRGB";
  std::string filter; // "/DCTDecode" or "/FlateDecode"
  std::string decode_parms;
  std::string stream_data;
  std::optional<std::string> smask_stream; // Flate-compressed 8-bit grayscale alpha
};

std::optional<PdfImageAsset> DecodeImageForPdf(std::span<const std::byte> raw_bytes,
                                               std::string image_name);

// ============================================================================
// HarfBuzz (hb-subset) TrueType / TTC Font Subsetter for PDF CIDFontType2
// ============================================================================

class PdfTrueTypeFont {
public:
  struct SubsetOutput {
    std::string ttf_binary;
    std::string widths_array;
    std::string tounicode_cmap;
    int ascent = 800;
    int descent = -200;
    int cap_height = 700;
    int bbox[4] = {-100, -250, 1100, 950};
  };

  PdfTrueTypeFont() = default;
  ~PdfTrueTypeFont();
  PdfTrueTypeFont(const PdfTrueTypeFont&) = delete;
  PdfTrueTypeFont& operator=(const PdfTrueTypeFont&) = delete;
  PdfTrueTypeFont(PdfTrueTypeFont&& other) noexcept;
  PdfTrueTypeFont& operator=(PdfTrueTypeFont&& other) noexcept;

  bool Load(std::string_view preferred_path = {});
  bool LoadLatin(bool bold, bool italic, bool mono, std::string_view preferred_path = {});
  bool LoadFromFile(const std::string& path);
  bool LoadFromBytes(std::span<const std::uint8_t> bytes, unsigned int face_index = 0);

  bool Loaded() const noexcept { return face_ != nullptr && font_ != nullptr; }
  bool HasUsedGlyphs() const noexcept { return !used_gids_.empty(); }

  std::uint16_t MapCodepoint(std::uint32_t cp);
  double AdvanceWidthPt(std::uint32_t cp, double font_pt) const;
  double MeasureTextPt(std::string_view utf8, double font_pt) const;
  std::string EncodeHexString(std::string_view utf8);
  std::optional<SubsetOutput> BuildSubset() const;

private:
  void Release() noexcept;
  std::uint16_t LookupGid(std::uint32_t cp) const;
  int AdvanceWidthUnits(std::uint16_t gid) const;
  static std::uint32_t DecodeNextCp(std::string_view s, std::size_t& pos);

  std::vector<std::uint8_t> owned_bytes_;
  hb_blob_t* blob_ = nullptr;
  hb_face_t* face_ = nullptr;
  hb_font_t* font_ = nullptr;
  unsigned int upem_ = 1000;
  int ascent_ = 800;
  int descent_ = -200;
  int cap_height_ = 700;
  int bbox_[4] = {-100, -250, 1100, 950};

  std::unordered_map<std::uint32_t, std::uint16_t> cp_to_gid_;
  std::map<std::uint16_t, std::uint32_t> used_gids_; // gid -> representative Unicode codepoint
};

} // namespace huxerui::office::internal
