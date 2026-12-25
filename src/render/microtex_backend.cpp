#include "render/microtex_backend.h"
#include "render/math_layout.h"

#include <hb.h>
#include <huxerui/text.h>

// MicroTeX pure C++ core headers
#include "box/box_single.h"
#include "core/core.h"
#include "core/formula.h"
#include "core/macro.h"
#include "fonts/fonts.h"
#include "graphic/graphic.h"
#include "render.h"

#include <algorithm>
#include <cmath>
#include <cstring>
#include <memory>
#include <mutex>
#include <string>
#include <unordered_map>
#include <vector>

namespace huxerui::office::internal {
namespace {

std::string CodepointToUtf8(std::uint32_t cp) {
  std::string out;
  if (cp < 0x80u) {
    out.push_back(static_cast<char>(cp));
  } else if (cp < 0x800u) {
    out.push_back(static_cast<char>(0xC0u | (cp >> 6)));
    out.push_back(static_cast<char>(0x80u | (cp & 0x3Fu)));
  } else if (cp < 0x10000u) {
    out.push_back(static_cast<char>(0xE0u | (cp >> 12)));
    out.push_back(static_cast<char>(0x80u | ((cp >> 6) & 0x3Fu)));
    out.push_back(static_cast<char>(0x80u | (cp & 0x3Fu)));
  } else {
    out.push_back(static_cast<char>(0xF0u | (cp >> 18)));
    out.push_back(static_cast<char>(0x80u | ((cp >> 12) & 0x3Fu)));
    out.push_back(static_cast<char>(0x80u | ((cp >> 6) & 0x3Fu)));
    out.push_back(static_cast<char>(0x80u | (cp & 0x3Fu)));
  }
  return out;
}

std::string WideToUtf8(const std::wstring& ws) {
  std::string out;
  out.reserve(ws.size() * 2);
  for (std::size_t i = 0; i < ws.size(); ++i) {
    const auto wc = static_cast<std::uint32_t>(ws[i]);
    if (wc == 0) break;
    if constexpr (sizeof(wchar_t) == 2) {
      if (wc >= 0xD800u && wc <= 0xDBFFu && i + 1 < ws.size()) {
        const auto lo = static_cast<std::uint32_t>(ws[i + 1]);
        if (lo >= 0xDC00u && lo <= 0xDFFFu) {
          const std::uint32_t cp = 0x10000u + (((wc - 0xD800u) << 10) | (lo - 0xDC00u));
          out.append(CodepointToUtf8(cp));
          ++i;
          continue;
        }
      }
    }
    out.append(CodepointToUtf8(wc));
  }
  return out;
}

std::wstring Utf8ToWide(std::string_view s) {
  std::wstring out;
  out.reserve(s.size());
  std::size_t i = 0;
  while (i < s.size()) {
    const unsigned char b0 = static_cast<unsigned char>(s[i++]);
    std::uint32_t cp = b0;
    if ((b0 & 0xE0u) == 0xC0u && i < s.size()) {
      cp = ((b0 & 0x1Fu) << 6) | (static_cast<unsigned char>(s[i++]) & 0x3Fu);
    } else if ((b0 & 0xF0u) == 0xE0u && i + 1 < s.size()) {
      const unsigned char b1 = static_cast<unsigned char>(s[i++]);
      const unsigned char b2 = static_cast<unsigned char>(s[i++]);
      cp = ((b0 & 0x0Fu) << 12) | ((b1 & 0x3Fu) << 6) | (b2 & 0x3Fu);
    } else if ((b0 & 0xF8u) == 0xF0u && i + 2 < s.size()) {
      const unsigned char b1 = static_cast<unsigned char>(s[i++]);
      const unsigned char b2 = static_cast<unsigned char>(s[i++]);
      const unsigned char b3 = static_cast<unsigned char>(s[i++]);
      cp = ((b0 & 0x07u) << 18) | ((b1 & 0x3Fu) << 12) | ((b2 & 0x3Fu) << 6) | (b3 & 0x3Fu);
    }
    if (cp == 0) continue;
    if constexpr (sizeof(wchar_t) == 2) {
      if (cp >= 0x10000u && cp <= 0x10FFFFu) {
        const std::uint32_t v = cp - 0x10000u;
        out.push_back(static_cast<wchar_t>(0xD800u + (v >> 10)));
        out.push_back(static_cast<wchar_t>(0xDC00u + (v & 0x3FFu)));
        continue;
      }
      if (cp > 0x10FFFFu) cp = 0xFFFDu;
    }
    out.push_back(static_cast<wchar_t>(cp));
  }
  return out;
}

struct CachedHbFont {
  hb_blob_t* blob = nullptr;
  hb_face_t* face = nullptr;
  hb_font_t* font = nullptr;
  float upem = 1000.0F;
  float ascender_ratio = 0.80F;

  ~CachedHbFont() {
    if (font) hb_font_destroy(font);
    if (face) hb_face_destroy(face);
    if (blob) hb_blob_destroy(blob);
  }
};

const CachedHbFont* GetCachedHbFont(std::string_view font_key, std::span<const std::uint8_t> bytes) {
  if (bytes.empty()) return nullptr;
  static std::mutex mu;
  static std::unordered_map<std::string, std::unique_ptr<CachedHbFont>> cache;
  std::lock_guard<std::mutex> lock(mu);
  const std::string key(font_key);
  if (auto it = cache.find(key); it != cache.end()) return it->second.get();

  auto entry = std::make_unique<CachedHbFont>();
  entry->blob = hb_blob_create(reinterpret_cast<const char*>(bytes.data()),
                               static_cast<unsigned int>(bytes.size()),
                               HB_MEMORY_MODE_READONLY, nullptr, nullptr);
  if (entry->blob) {
    hb_blob_make_immutable(entry->blob);
    entry->face = hb_face_create(entry->blob, 0);
  }
  if (entry->face) {
    hb_face_make_immutable(entry->face);
    entry->font = hb_font_create(entry->face);
  }
  if (entry->font) {
    const unsigned int u = std::max<unsigned int>(1, hb_face_get_upem(entry->face));
    entry->upem = static_cast<float>(u);
    hb_font_set_scale(entry->font, static_cast<int>(u), static_cast<int>(u));
    hb_font_extents_t ext{};
    if (hb_font_get_h_extents(entry->font, &ext) && ext.ascender > 0) {
      entry->ascender_ratio = static_cast<float>(ext.ascender) / entry->upem;
    }
    hb_font_make_immutable(entry->font);
  }
  const CachedHbFont* ptr = entry.get();
  cache.emplace(key, std::move(entry));
  return ptr;
}

const huxerui::FontFamily* GetCachedHuxerFontFamily(std::string_view font_key,
                                                    std::span<const std::uint8_t> bytes) {
  if (bytes.empty()) return nullptr;
  static std::mutex mu;
  static std::unordered_map<std::string, std::optional<huxerui::FontFamily>> cache;
  std::lock_guard<std::mutex> lock(mu);
  const std::string key(font_key);
  if (auto it = cache.find(key); it != cache.end()) {
    return it->second ? &*it->second : nullptr;
  }

  huxerui::Bytes owned(bytes.size());
  std::memcpy(owned.data(), bytes.data(), bytes.size());
  std::vector<huxerui::Bytes> list;
  list.push_back(std::move(owned));
  std::optional<huxerui::FontFamily> loaded;
  try {
    loaded = huxerui::FontFamily::FromBytes(std::move(list));
  } catch (...) {
    loaded.reset();
  }
  auto [it, _] = cache.emplace(key, std::move(loaded));
  return it->second ? &*it->second : nullptr;
}

// 2D affine matrix: [a c tx; b d ty; 0 0 1]
struct Mat2D {
  float a = 1.0F, b = 0.0F;
  float c = 0.0F, d = 1.0F;
  float tx = 0.0F, ty = 0.0F;

  void Translate(float dx, float dy) {
    tx += a * dx + c * dy;
    ty += b * dx + d * dy;
  }

  void Scale(float sx, float sy) {
    a *= sx;
    b *= sx;
    c *= sy;
    d *= sy;
  }

  void Rotate(float rad) {
    const float cs = std::cos(rad);
    const float sn = std::sin(rad);
    const float na = a * cs + c * sn;
    const float nb = b * cs + d * sn;
    const float nc = -a * sn + c * cs;
    const float nd = -b * sn + d * cs;
    a = na; b = nb; c = nc; d = nd;
  }

  std::pair<float, float> Apply(float x, float y) const {
    return {a * x + c * y + tx, b * x + d * y + ty};
  }

  float ScaleX() const { return std::hypot(a, b); }
  float ScaleY() const { return std::hypot(c, d); }
};

std::string NormalizeFontKey(const std::string& path_or_name) {
  const std::size_t slash = path_or_name.find_last_of("/\\");
  return (slash == std::string::npos) ? path_or_name : path_or_name.substr(slash + 1);
}

class OfficeTexFont final : public tex::Font {
public:
  OfficeTexFont(std::string path_or_name, int style, float size)
      : key_(NormalizeFontKey(path_or_name)),
        style_(style),
        size_(size),
        embedded_(FindEmbeddedMicroTeXFont(path_or_name)) {}

  float getSize() const override { return size_; }

  tex::sptr<tex::Font> deriveFont(int style) const override {
    return std::make_shared<OfficeTexFont>(key_, style, size_);
  }

  bool operator==(const tex::Font& f) const override {
    const auto* o = dynamic_cast<const OfficeTexFont*>(&f);
    return o && o->key_ == key_ && o->style_ == style_ && std::fabs(o->size_ - size_) < 1e-4F;
  }

  bool operator!=(const tex::Font& f) const override { return !(*this == f); }

  const std::string& Key() const noexcept { return key_; }
  int Style() const noexcept { return style_; }
  std::span<const std::uint8_t> EmbeddedBytes() const noexcept { return embedded_; }

  float AscenderRatio() const {
    if (const auto* hb = GetCachedHbFont(key_, embedded_)) return hb->ascender_ratio;
    return 0.82F;
  }

  huxerui::Font ResolveHuxerFont(float pixel_size) const {
    const float fs = std::max(4.0F, pixel_size);
    if (!embedded_.empty()) {
      if (const auto* fam = GetCachedHuxerFontFamily(key_, embedded_)) {
        return huxerui::Font::FromFamily(*fam, fs);
      }
    }
    huxerui::Font f = huxerui::Font::System(fs);
    if (style_ & tex::BOLD) f = f.WithWeight(huxerui::FontWeight::Bold);
    if (style_ & tex::ITALIC) f = f.WithSlant(huxerui::FontSlant::Italic);
    return f;
  }

private:
  std::string key_;
  int style_ = tex::PLAIN;
  float size_ = 1.0F;
  std::span<const std::uint8_t> embedded_;
};

class OfficeTexTextLayout final : public tex::TextLayout {
public:
  OfficeTexTextLayout(std::wstring text, tex::sptr<OfficeTexFont> font)
      : text_(std::move(text)), font_(std::move(font)) {}

  void getBounds(tex::Rect& bounds) override {
    const float fs = font_ ? font_->getSize() : 10.0F;
    float w = 0.0F;
    const CachedHbFont* hb = font_ ? GetCachedHbFont(font_->Key(), font_->EmbeddedBytes()) : nullptr;
    for (wchar_t wc : text_) {
      if (wc == 0) break;
      const auto cp = static_cast<std::uint32_t>(wc);
      if (hb && hb->font) {
        hb_codepoint_t gid = 0;
        if (hb_font_get_nominal_glyph(hb->font, cp, &gid)) {
          w += (static_cast<float>(hb_font_get_glyph_h_advance(hb->font, gid)) / hb->upem) * fs;
          continue;
        }
      }
      w += fs * (cp > 0xFFu ? 0.96F : 0.54F);
    }
    bounds.x = 0.0F;
    bounds.y = -fs * 0.80F;
    bounds.w = std::max(0.0F, w);
    bounds.h = fs;
  }

  void draw(tex::Graphics2D& g2, float x, float y) override {
    const tex::Font* prev = g2.getFont();
    if (font_) g2.setFont(font_.get());
    g2.drawText(text_, x, y);
    g2.setFont(prev);
  }

private:
  std::wstring text_;
  tex::sptr<OfficeTexFont> font_;
};

class BaseTexGraphics2D : public tex::Graphics2D {
public:
  void setColor(tex::color c) override { color_ = c; }
  tex::color getColor() const override { return color_; }
  void setStroke(const tex::Stroke& s) override { stroke_ = s; }
  const tex::Stroke& getStroke() const override { return stroke_; }
  void setStrokeWidth(float w) override { stroke_.lineWidth = w; }
  const tex::Font* getFont() const override { return font_; }
  void setFont(const tex::Font* font) override { font_ = dynamic_cast<const OfficeTexFont*>(font); }

  void translate(float dx, float dy) override { mat_.Translate(dx, dy); }
  void scale(float sx, float sy) override {
    sx_ *= sx;
    sy_ *= sy;
    mat_.Scale(sx, sy);
  }
  void rotate(float angle) override { mat_.Rotate(angle); }
  void rotate(float angle, float px, float py) override {
    mat_.Translate(px, py);
    mat_.Rotate(angle);
    mat_.Translate(-px, -py);
  }
  void reset() override {
    mat_ = Mat2D{};
    sx_ = sy_ = 1.0F;
  }
  float sx() const override { return sx_; }
  float sy() const override { return sy_; }

protected:
  tex::color color_ = tex::black;
  tex::Stroke stroke_{};
  const OfficeTexFont* font_ = nullptr;
  Mat2D mat_{};
  float sx_ = 1.0F;
  float sy_ = 1.0F;
};

struct RecordedGlyph {
  std::string font_key;
  std::span<const std::uint8_t> embedded_bytes;
  int style = tex::PLAIN;
  float ascender_ratio = 0.82F;
  std::string utf8;
  std::uint32_t single_cp = 0; // non-zero if single codepoint glyph
  float x = 0.0F;
  float y = 0.0F; // baseline y
  float size = 12.0F;
  float sx_ratio = 1.0F;
  bool has_custom_color = false;
  huxerui::Color custom_color{};
};

struct RecordedLine {
  float x1 = 0.0F, y1 = 0.0F, x2 = 0.0F, y2 = 0.0F, width = 1.0F;
  bool has_custom_color = false;
  huxerui::Color custom_color{};
};

struct RecordedRect {
  float x = 0.0F, y = 0.0F, w = 0.0F, h = 0.0F;
  float border_width = 0.0F; // 0 => fill, >0 => stroke
  float corner_radius = 0.0F;
  bool has_custom_color = false;
  huxerui::Color custom_color{};
};

struct MicroTeXDisplayList {
  float width = 0.0F;
  float height = 0.0F;
  float depth = 0.0F;
  bool ok = false;
  std::vector<RecordedGlyph> glyphs;
  std::vector<RecordedLine> lines;
  std::vector<RecordedRect> rects;
};

huxerui::Color ResolveRecordedColor(bool has_custom, huxerui::Color custom, huxerui::Color fallback_ink) noexcept {
  return has_custom ? custom : fallback_ink;
}

huxerui::Font ResolveHuxerFontFromKey(std::string_view key, std::span<const std::uint8_t> embedded,
                                      int style, float pixel_size) {
  const float fs = std::max(4.0F, pixel_size);
  if (!embedded.empty()) {
    if (const auto* fam = GetCachedHuxerFontFamily(key, embedded)) {
      return huxerui::Font::FromFamily(*fam, fs);
    }
  }
  huxerui::Font f = huxerui::Font::System(fs);
  if (style & tex::BOLD) f = f.WithWeight(huxerui::FontWeight::Bold);
  if (style & tex::ITALIC) f = f.WithSlant(huxerui::FontSlant::Italic);
  return f;
}

class RecordingTexGraphics2D final : public BaseTexGraphics2D {
public:
  explicit RecordingTexGraphics2D(MicroTeXDisplayList& out) : out_(out) {}

  void drawChar(wchar_t c, float x, float y) override {
    std::wstring ws(1, c);
    RecordText(ws, static_cast<std::uint32_t>(c), x, y);
  }

  void drawText(const std::wstring& s, float x, float y) override {
    if (s.empty()) return;
    const std::uint32_t single = (s.size() == 1) ? static_cast<std::uint32_t>(s[0]) : 0u;
    RecordText(s, single, x, y);
  }

  void drawLine(float x1, float y1, float x2, float y2) override {
    const auto [p1x, p1y] = mat_.Apply(x1, y1);
    const auto [p2x, p2y] = mat_.Apply(x2, y2);
    const auto [has_c, col] = CaptureColor();
    out_.lines.push_back(RecordedLine{
        .x1 = p1x,
        .y1 = p1y,
        .x2 = p2x,
        .y2 = p2y,
        .width = std::max(0.5F, stroke_.lineWidth * mat_.ScaleY()),
        .has_custom_color = has_c,
        .custom_color = col,
    });
  }

  void drawRect(float x, float y, float w, float h) override { RecordRect(x, y, w, h, true, 0.0F); }
  void fillRect(float x, float y, float w, float h) override { RecordRect(x, y, w, h, false, 0.0F); }
  void drawRoundRect(float x, float y, float w, float h, float rx, float ry) override {
    RecordRect(x, y, w, h, true, std::max(rx, ry) * mat_.ScaleY());
  }
  void fillRoundRect(float x, float y, float w, float h, float rx, float ry) override {
    RecordRect(x, y, w, h, false, std::max(rx, ry) * mat_.ScaleY());
  }

private:
  std::pair<bool, huxerui::Color> CaptureColor() const {
    if (color_ == tex::black) return {false, {}};
    const std::uint8_t a = static_cast<std::uint8_t>((color_ >> 24) & 0xFFu);
    if (a == 0) return {false, {}};
    const std::uint8_t r = static_cast<std::uint8_t>((color_ >> 16) & 0xFFu);
    const std::uint8_t g = static_cast<std::uint8_t>((color_ >> 8) & 0xFFu);
    const std::uint8_t b = static_cast<std::uint8_t>(color_ & 0xFFu);
    return {true, huxerui::Color::Rgb(r, g, b, static_cast<float>(a) / 255.0F)};
  }

  void RecordText(const std::wstring& s, std::uint32_t single_cp, float x, float y) {
    const std::string utf8 = WideToUtf8(s);
    if (utf8.empty()) return;
    const float fsize = font_ ? font_->getSize() : 1.0F;
    const float sc_x = std::max(0.01F, mat_.ScaleX());
    const float sc_y = std::max(0.01F, mat_.ScaleY());
    const float px_size = std::max(4.0F, fsize * sc_y);
    const auto [gx, gy] = mat_.Apply(x, y);
    const auto [has_c, col] = CaptureColor();
    out_.glyphs.push_back(RecordedGlyph{
        .font_key = font_ ? font_->Key() : std::string{},
        .embedded_bytes = font_ ? font_->EmbeddedBytes() : std::span<const std::uint8_t>{},
        .style = font_ ? font_->Style() : tex::PLAIN,
        .ascender_ratio = font_ ? font_->AscenderRatio() : 0.82F,
        .utf8 = utf8,
        .single_cp = single_cp,
        .x = gx,
        .y = gy,
        .size = px_size,
        .sx_ratio = sc_x / sc_y,
        .has_custom_color = has_c,
        .custom_color = col,
    });
  }

  void RecordRect(float x, float y, float w, float h, bool stroke, float radius) {
    const auto [p1x, p1y] = mat_.Apply(x, y);
    const auto [p2x, p2y] = mat_.Apply(x + w, y + h);
    const auto [has_c, col] = CaptureColor();
    out_.rects.push_back(RecordedRect{
        .x = std::min(p1x, p2x),
        .y = std::min(p1y, p2y),
        .w = stroke ? std::fabs(p2x - p1x) : std::max(0.45F, std::fabs(p2x - p1x)),
        .h = stroke ? std::fabs(p2y - p1y) : std::max(0.60F, std::fabs(p2y - p1y)),
        .border_width = stroke ? std::max(0.5F, stroke_.lineWidth * mat_.ScaleY()) : 0.0F,
        .corner_radius = radius,
        .has_custom_color = has_c,
        .custom_color = col,
    });
  }

  MicroTeXDisplayList& out_;
};

std::mutex& MicroTeXMutex() {
  static std::mutex mu;
  return mu;
}

void EnsureMicroTeXInitializedLocked() {
  static bool attempted = false;
  if (attempted) return;
  attempted = true;
  // Initialize MicroTeX built-in compiled tables directly (no filesystem/env probing -> 100% iOS/Android/WASM safe)
  tex::NewCommandMacro::_init_();
  tex::DefaultTeXFont::_init_();
  tex::Formula::_init_();
  tex::TextRenderingBox::_init_();
}

bool IsUnsafeLaTeXMacroInput(std::string_view latex) noexcept {
  return latex.size() > 4096 ||
         latex.find("\\newcommand") != std::string_view::npos ||
         latex.find("\\renewcommand") != std::string_view::npos ||
         latex.find("\\def") != std::string_view::npos;
}

std::shared_ptr<const MicroTeXDisplayList> GetCachedDisplayList(std::string_view expr, float text_size) {
  if (expr.empty() || expr.size() > 4096) return nullptr;
  const int size_q = std::max(24, static_cast<int>(std::lround(std::clamp(text_size, 6.0F, 96.0F) * 4.0F)));
  const float quant_size = static_cast<float>(size_q) * 0.25F;
  std::string cache_key;
  cache_key.reserve(expr.size() + 12);
  cache_key.append(expr);
  cache_key.push_back('\x1F');
  cache_key.append(std::to_string(size_q));

  std::lock_guard<std::mutex> lock(MicroTeXMutex());
  static std::unordered_map<std::string, std::shared_ptr<const MicroTeXDisplayList>> cache;
  if (auto it = cache.find(cache_key); it != cache.end()) {
    return it->second;
  }

  EnsureMicroTeXInitializedLocked();
  auto dl = std::make_shared<MicroTeXDisplayList>();
  const std::string latex_str = ConvertExpressionToLaTeX(expr);
  if (!latex_str.empty() && !IsUnsafeLaTeXMacroInput(latex_str)) {
    try {
      tex::Formula formula(Utf8ToWide(latex_str));
      tex::TeXRenderBuilder builder;
      // Do NOT set setWidth/setLineSpace: MicroTeX's BoxSplitter::split has an upstream infinite-loop hazard on
      // unbreakable prefixes, and mainstream Word display equations never wrap internally — they scale uniformly.
      builder.setStyle(tex::TexStyle::display)
          .setTextSize(quant_size)
          .setForeground(tex::black)
          .setTrueValues(true);
      std::unique_ptr<tex::TeXRender> render(builder.build(formula));
      if (render) {
        dl->width = static_cast<float>(std::max(1, render->getWidth()));
        dl->height = static_cast<float>(std::max(1, render->getHeight()));
        dl->depth = static_cast<float>(std::max(0, render->getDepth()));
        RecordingTexGraphics2D rec(*dl);
        render->draw(rec, 0, 0);
        dl->ok = true;
      }
    } catch (...) {
      dl->ok = false;
    }
  }

  if (cache.size() >= 256) {
    cache.clear();
  }
  cache.emplace(std::move(cache_key), dl);
  return dl;
}

float ComputeUniformScale(const MicroTeXDisplayList& dl, float max_width) noexcept {
  if (max_width > 20.0F && dl.width > max_width) {
    return std::max(0.35F, max_width / dl.width);
  }
  return 1.0F;
}

std::string MathNodeToLaTeX(const MathNode& node) {
  auto map_sym = [](const std::string& s) -> std::string {
    if (s == "\xC2\xB1") return "\\pm ";
    if (s == "\xE2\x89\xA0") return "\\neq ";
    if (s == "\xE2\x89\xA4") return "\\leq ";
    if (s == "\xE2\x89\xA5") return "\\geq ";
    if (s == "\xE2\x86\x92") return "\\to ";
    if (s == "\xC3\x97") return "\\times ";
    if (s == "\xC3\xB7") return "\\div ";
    if (s == "\xC2\xB7") return "\\cdot ";
    if (s == "\xE2\x80\xA6") return "\\dots ";
    if (s == "\xCF\x80") return "\\pi ";
    if (s == "\xCE\xB1") return "\\alpha ";
    if (s == "\xCE\xB2") return "\\beta ";
    if (s == "\xCE\xB3") return "\\gamma ";
    if (s == "\xCE\xB4") return "\\delta ";
    if (s == "\xCE\x94") return "\\Delta ";
    if (s == "\xCE\xB5") return "\\epsilon ";
    if (s == "\xCE\xB8") return "\\theta ";
    if (s == "\xCE\xBB") return "\\lambda ";
    if (s == "\xCE\xBC") return "\\mu ";
    if (s == "\xCF\x83") return "\\sigma ";
    if (s == "\xCE\xA3") return "\\Sigma ";
    if (s == "\xCF\x86") return "\\phi ";
    if (s == "\xCF\x89") return "\\omega ";
    if (s == "\xCE\xA9") return "\\Omega ";
    if (s == "\xE2\x88\x9E") return "\\infty ";
    if (s == "\xE2\x88\x82") return "\\partial ";
    if (s == "\xE2\x88\x91") return "\\sum";
    if (s == "\xE2\x88\xAB") return "\\int";
    if (s == "\xE2\x88\x8F") return "\\prod";
    if (s == "\xE2\x88\xAE") return "\\oint";
    if (s == "\xE2\x8B\x83") return "\\bigcup";
    if (s == "\xE2\x8B\x82") return "\\bigcap";
    if (s == "\xE2\x88\x92") return "-";
    if (s == "\xE2\x88\x93") return "\\mp ";
    if (s == "\xE2\x89\x88") return "\\approx ";
    if (s == "\xE2\x89\xA1") return "\\equiv ";
    if (s == "\xE2\x86\x90") return "\\leftarrow ";
    if (s == "\xE2\x87\x92") return "\\Rightarrow ";
    if (s == "\xE2\x87\x90") return "\\Leftarrow ";
    if (s == "\xE2\x87\x94") return "\\Leftrightarrow ";
    if (s == "\xE2\x88\x88") return "\\in ";
    if (s == "\xE2\x88\x89") return "\\notin ";
    if (s == "\xE2\x8A\x82") return "\\subset ";
    if (s == "\xE2\x8A\x86") return "\\subseteq ";
    if (s == "\xE2\x88\xAA") return "\\cup ";
    if (s == "\xE2\x88\xA9") return "\\cap ";
    if (s == "\xE2\x88\x80") return "\\forall ";
    if (s == "\xE2\x88\x83") return "\\exists ";
    if (s == "\xE2\x88\x87") return "\\nabla ";
    if (s == "\xE2\x88\x9D") return "\\propto ";
    if (s == "\xE2\x88\xBC") return "\\sim ";
    if (s == "\xE2\x89\x85") return "\\cong ";
    if (s == "\xE2\x84\x93") return "\\ell ";
    if (s == "\xE2\x84\x8F") return "\\hbar ";
    if (s == "\xE2\x88\x85") return "\\emptyset ";
    if (s == "\xE2\x88\xA0") return "\\angle ";
    if (s == "\xE2\x8A\xA5") return "\\perp ";
    if (s == "\xE2\x88\xA5") return "\\parallel ";
    if (s == "sin" || s == "cos" || s == "tan" || s == "cot" || s == "sec" || s == "csc" ||
        s == "log" || s == "ln" || s == "lim" || s == "exp" || s == "max" || s == "min" ||
        s == "det" || s == "gcd") {
      return "\\" + s + " ";
    }
    return s;
  };
  switch (node.kind) {
    case MathNodeKind::Text: {
      std::string out = map_sym(node.text);
      if (!node.italic && !node.is_big_op && out == node.text && node.text.size() >= 2 &&
          std::all_of(node.text.begin(), node.text.end(), [](unsigned char c) {
            return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z');
          })) {
        return "\\mathrm{" + out + "}";
      }
      return out;
    }
    case MathNodeKind::Operator:
      return map_sym(node.text);
    case MathNodeKind::Row: {
      std::string out;
      for (const auto& ch : node.children) out += MathNodeToLaTeX(ch);
      return out;
    }
    case MathNodeKind::Group: {
      std::string inner;
      for (const auto& ch : node.children) inner += MathNodeToLaTeX(ch);
      return node.show_parens ? ("\\left(" + inner + "\\right)") : ("{" + inner + "}");
    }
    case MathNodeKind::Fraction: {
      const std::string n = node.num ? MathNodeToLaTeX(*node.num) : "";
      const std::string d = node.den ? MathNodeToLaTeX(*node.den) : "";
      return "\\frac{" + n + "}{" + d + "}";
    }
    case MathNodeKind::Radical: {
      const std::string b = node.body ? MathNodeToLaTeX(*node.body) : "";
      return "\\sqrt{" + b + "}";
    }
    case MathNodeKind::Script: {
      std::string out = node.body ? MathNodeToLaTeX(*node.body) : "";
      if (node.sub) out += "_{" + MathNodeToLaTeX(*node.sub) + "}";
      if (node.sup) out += "^{" + MathNodeToLaTeX(*node.sup) + "}";
      return out;
    }
  }
  return {};
}

} // namespace

std::string ConvertExpressionToLaTeX(std::string_view expr) {
  if (expr.empty()) return {};
  // Already native LaTeX (e.g. \frac, \sqrt, \begin{pmatrix}, \sum, \int, \left, \alpha, \pm)
  if (expr.find('\\') != std::string_view::npos) {
    return std::string(expr);
  }
  return MathNodeToLaTeX(ParseMathExpression(expr));
}

MicroTeXMetrics MeasureMicroTeX(std::string_view expr, float text_size, float max_width) {
  auto dl = GetCachedDisplayList(expr, text_size);
  if (!dl || !dl->ok) return {};
  const float sc = ComputeUniformScale(*dl, max_width);
  return MicroTeXMetrics{
      .width = std::max(1.0F, dl->width * sc),
      .height = std::max(1.0F, dl->height * sc),
      .depth = std::max(0.0F, dl->depth * sc),
      .ok = true,
  };
}

bool RenderMicroTeXVector(std::string_view expr, float text_size, float max_width,
                          float origin_x, float origin_y, const MicroTeXVectorCallbacks& cb) {
  auto dl = GetCachedDisplayList(expr, text_size);
  if (!dl || !dl->ok) return false;
  const float sc = ComputeUniformScale(*dl, max_width);
  for (const auto& r : dl->rects) {
    if (r.border_width > 0.0F) {
      if (cb.stroke_rect) {
        cb.stroke_rect(origin_x + r.x * sc, origin_y + r.y * sc, r.w * sc, r.h * sc,
                       std::max(0.4F, r.border_width * sc));
      }
    } else if (cb.fill_rect) {
      cb.fill_rect(origin_x + r.x * sc, origin_y + r.y * sc,
                   std::max(0.4F, r.w * sc), std::max(0.5F, r.h * sc));
    }
  }
  for (const auto& l : dl->lines) {
    if (cb.draw_line) {
      cb.draw_line(origin_x + l.x1 * sc, origin_y + l.y1 * sc,
                   origin_x + l.x2 * sc, origin_y + l.y2 * sc,
                   std::max(0.45F, l.width * sc));
    }
  }
  for (const auto& g : dl->glyphs) {
    const float gx = origin_x + g.x * sc;
    const float gy = origin_y + g.y * sc;
    const float pt_size = std::max(4.0F, g.size * sc);
    if (g.single_cp != 0 && !g.embedded_bytes.empty() && cb.draw_glyph) {
      cb.draw_glyph(g.font_key, g.embedded_bytes, g.single_cp, gx, gy, pt_size, g.sx_ratio, 1.0F);
    } else if (cb.draw_text) {
      cb.draw_text(g.utf8, (g.style & tex::BOLD) != 0, (g.style & tex::ITALIC) != 0, gx, gy, pt_size);
    }
  }
  return true;
}

void MicroTeXLayoutBatch::Paint(huxerui::PaintContext& paint, float origin_x, float origin_y) const {
  if (!ok) return;
  for (const auto& r : rects) {
    const huxerui::Rect dst{origin_x + r.rect.x, origin_y + r.rect.y, r.rect.width, r.rect.height};
    if (r.border_width > 0.0F) {
      if (r.corner_radius > 0.1F) {
        paint.DrawBorder(dst, r.color, huxerui::StrokeStyle{.width = r.border_width},
                         huxerui::CornerRadii{r.corner_radius});
      } else {
        paint.DrawBorder(dst, r.color, huxerui::StrokeStyle{.width = r.border_width});
      }
    } else {
      if (r.corner_radius > 0.1F) {
        paint.DrawRect(dst, r.color, huxerui::CornerRadii{r.corner_radius});
      } else {
        paint.DrawRect(dst, r.color);
      }
    }
  }
  for (const auto& l : lines) {
    paint.DrawLine({origin_x + l.x1, origin_y + l.y1},
                   {origin_x + l.x2, origin_y + l.y2},
                   l.color, huxerui::StrokeStyle{.width = l.width});
  }
  for (const auto& t : texts) {
    const bool need_stretch = std::fabs(t.sx_ratio - 1.0F) > 0.04F;
    const float dx = origin_x + t.anchor_x;
    if (need_stretch) {
      paint.PushTransform(huxerui::Transform2D{
          .m11 = t.sx_ratio,
          .m12 = 0.0F,
          .m21 = 0.0F,
          .m22 = 1.0F,
          .translate_x = dx * (1.0F - t.sx_ratio),
          .translate_y = 0.0F,
      });
    }
    paint.DrawText({origin_x + t.x, origin_y + t.y}, t.layout);
    if (need_stretch) paint.PopTransform();
  }
}

MicroTeXLayoutBatch BuildMicroTeXLayoutBatch(huxerui::TextMeasurer& measurer, std::string_view expr,
                                             float text_size_px, float max_width_px, huxerui::Color ink) {
  MicroTeXLayoutBatch batch;
  auto dl = GetCachedDisplayList(expr, text_size_px);
  if (!dl || !dl->ok) return batch;
  const float sc = ComputeUniformScale(*dl, max_width_px);
  batch.width = std::max(1.0F, dl->width * sc);
  batch.height = std::max(1.0F, dl->height * sc);
  batch.depth = std::max(0.0F, dl->depth * sc);
  batch.ok = true;

  batch.rects.reserve(dl->rects.size());
  for (const auto& r : dl->rects) {
    batch.rects.push_back(MicroTeXLayoutBatch::RectItem{
        .rect = huxerui::Rect{r.x * sc, r.y * sc,
                              r.border_width > 0.0F ? r.w * sc : std::max(0.5F, r.w * sc),
                              r.border_width > 0.0F ? r.h * sc : std::max(0.65F, r.h * sc)},
        .color = ResolveRecordedColor(r.has_custom_color, r.custom_color, ink),
        .border_width = r.border_width > 0.0F ? std::max(0.7F, r.border_width * sc) : 0.0F,
        .corner_radius = r.corner_radius * sc,
    });
  }

  batch.lines.reserve(dl->lines.size());
  for (const auto& l : dl->lines) {
    batch.lines.push_back(MicroTeXLayoutBatch::LineItem{
        .x1 = l.x1 * sc,
        .y1 = l.y1 * sc,
        .x2 = l.x2 * sc,
        .y2 = l.y2 * sc,
        .width = std::max(0.75F, l.width * sc),
        .color = ResolveRecordedColor(l.has_custom_color, l.custom_color, ink),
    });
  }

  batch.texts.reserve(dl->glyphs.size());
  const huxerui::TextLayoutOptions tlo{
      .align = huxerui::TextAlign::Leading,
      .vertical_align = huxerui::TextVerticalAlign::Top,
      .wrap = huxerui::TextWrap::NoWrap,
  };
  for (const auto& g : dl->glyphs) {
    const float px_size = std::max(4.0F, g.size * sc);
    const float asc = g.ascender_ratio * px_size;
    const huxerui::Font hf = ResolveHuxerFontFromKey(g.font_key, g.embedded_bytes, g.style, px_size);
    const float box_w = std::max(px_size * 2.5F, static_cast<float>(g.utf8.size()) * px_size * 1.4F);
    const huxerui::Color col = ResolveRecordedColor(g.has_custom_color, g.custom_color, ink);
    huxerui::TextLayout tl = measurer.CreateTextLayout(huxerui::AttributedText(g.utf8),
                                                       huxerui::TextStyle{hf, col}, box_w, tlo);
    batch.texts.push_back(MicroTeXLayoutBatch::TextItem{
        .x = g.x * sc,
        .y = g.y * sc - asc,
        .anchor_x = g.x * sc,
        .sx_ratio = g.sx_ratio,
        .layout = std::move(tl),
    });
  }
  return batch;
}

bool RenderMicroTeXToPaintContext(huxerui::PaintContext& paint, std::string_view expr,
                                  float text_size_px, float max_width_px,
                                  float origin_x, float origin_y, huxerui::Color ink) {
  auto dl = GetCachedDisplayList(expr, text_size_px);
  if (!dl || !dl->ok) return false;
  const float sc = ComputeUniformScale(*dl, max_width_px);
  for (const auto& r : dl->rects) {
    const huxerui::Color col = ResolveRecordedColor(r.has_custom_color, r.custom_color, ink);
    const huxerui::Rect dst{origin_x + r.x * sc, origin_y + r.y * sc,
                            r.border_width > 0.0F ? r.w * sc : std::max(0.5F, r.w * sc),
                            r.border_width > 0.0F ? r.h * sc : std::max(0.65F, r.h * sc)};
    if (r.border_width > 0.0F) {
      paint.DrawBorder(dst, col, huxerui::StrokeStyle{.width = std::max(0.7F, r.border_width * sc)},
                       huxerui::CornerRadii{r.corner_radius * sc});
    } else {
      paint.DrawRect(dst, col, huxerui::CornerRadii{r.corner_radius * sc});
    }
  }
  for (const auto& l : dl->lines) {
    paint.DrawLine({origin_x + l.x1 * sc, origin_y + l.y1 * sc},
                   {origin_x + l.x2 * sc, origin_y + l.y2 * sc},
                   ResolveRecordedColor(l.has_custom_color, l.custom_color, ink),
                   huxerui::StrokeStyle{.width = std::max(0.75F, l.width * sc)});
  }
  for (const auto& g : dl->glyphs) {
    const float px_size = std::max(4.0F, g.size * sc);
    const float asc = g.ascender_ratio * px_size;
    const huxerui::Font hf = ResolveHuxerFontFromKey(g.font_key, g.embedded_bytes, g.style, px_size);
    const float box_w = std::max(px_size * 2.5F, static_cast<float>(g.utf8.size()) * px_size * 1.4F);
    const float dx = origin_x + g.x * sc;
    const float dy = origin_y + g.y * sc;
    const bool need_stretch = std::fabs(g.sx_ratio - 1.0F) > 0.04F;
    if (need_stretch) {
      paint.PushTransform(huxerui::Transform2D{
          .m11 = g.sx_ratio,
          .m12 = 0.0F,
          .m21 = 0.0F,
          .m22 = 1.0F,
          .translate_x = dx * (1.0F - g.sx_ratio),
          .translate_y = 0.0F,
      });
    }
    paint.DrawText(huxerui::Rect{dx, dy - asc, box_w, px_size * 1.6F}, g.utf8,
                   huxerui::TextStyle{hf, ResolveRecordedColor(g.has_custom_color, g.custom_color, ink)},
                   huxerui::TextLayoutOptions{.align = huxerui::TextAlign::Leading,
                                              .vertical_align = huxerui::TextVerticalAlign::Top,
                                              .wrap = huxerui::TextWrap::NoWrap});
    if (need_stretch) paint.PopTransform();
  }
  return true;
}

} // namespace huxerui::office::internal

// MicroTeX platform factory hooks (implemented portably via OfficeTexFont / OfficeTexTextLayout)
namespace tex {

Font* Font::create(const std::string& file, float size) {
  return new huxerui::office::internal::OfficeTexFont(file, PLAIN, size);
}

sptr<Font> Font::_create(const std::string& name, int style, float size) {
  return std::make_shared<huxerui::office::internal::OfficeTexFont>(name, style, size);
}

sptr<TextLayout> TextLayout::create(const std::wstring& src, const sptr<Font>& font) {
  auto of = std::dynamic_pointer_cast<huxerui::office::internal::OfficeTexFont>(font);
  return std::make_shared<huxerui::office::internal::OfficeTexTextLayout>(src, std::move(of));
}

} // namespace tex
