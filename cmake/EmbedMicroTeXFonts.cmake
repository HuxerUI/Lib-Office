# Generates a self-contained C++ translation unit embedding MicroTeX's Computer Modern / AMS
# TrueType math fonts (~480 KB total) so MicroTeX works identically across macOS, Windows,
# Linux, iOS, Android, and WebAssembly without external filesystem font lookups.

function(huxerui_office_generate_microtex_fonts fonts_dir output_cpp)
    if (EXISTS "${output_cpp}")
        return()
    endif ()

    get_filename_component(out_dir "${output_cpp}" DIRECTORY)
    file(MAKE_DIRECTORY "${out_dir}")

    file(GLOB_RECURSE ttf_files CONFIGURE_DEPENDS "${fonts_dir}/*.ttf")
    list(SORT ttf_files)

    set(body "#include <cstddef>\n#include <cstdint>\n#include <span>\n#include <string_view>\n\n")
    string(APPEND body "namespace huxerui::office::internal {\nnamespace {\n")

    set(table_entries "")
    set(idx 0)
    foreach (ttf_path IN LISTS ttf_files)
        get_filename_component(fname "${ttf_path}" NAME)
        file(READ "${ttf_path}" hex_data HEX)
        string(LENGTH "${hex_data}" hex_len)
        math(EXPR byte_len "${hex_len} / 2")
        string(REGEX REPLACE "([0-9a-f][0-9a-f])" "0x\\1," c_bytes "${hex_data}")
        string(APPEND body "alignas(4) const std::uint8_t kTexFont_${idx}[] = {${c_bytes}};\n")
        string(APPEND table_entries "  {\"${fname}\", std::span<const std::uint8_t>(kTexFont_${idx}, ${byte_len})},\n")
        math(EXPR idx "${idx} + 1")
    endforeach ()

    string(APPEND body "struct EmbeddedTexFontEntry {\n  std::string_view name;\n  std::span<const std::uint8_t> bytes;\n};\n")
    string(APPEND body "const EmbeddedTexFontEntry kEmbeddedTexFonts[] = {\n${table_entries}};\n")
    string(APPEND body "} // namespace\n\n")
    string(APPEND body "std::span<const std::uint8_t> FindEmbeddedMicroTeXFont(std::string_view path_or_name) noexcept {\n")
    string(APPEND body "  const std::size_t slash = path_or_name.find_last_of(\"/\\\\\");\n")
    string(APPEND body "  const std::string_view base = (slash == std::string_view::npos) ? path_or_name : path_or_name.substr(slash + 1);\n")
    string(APPEND body "  for (const auto& entry : kEmbeddedTexFonts) {\n")
    string(APPEND body "    if (entry.name == base) return entry.bytes;\n")
    string(APPEND body "  }\n")
    string(APPEND body "  return {};\n")
    string(APPEND body "}\n")
    string(APPEND body "} // namespace huxerui::office::internal\n")

    file(WRITE "${output_cpp}" "${body}")
endfunction()
