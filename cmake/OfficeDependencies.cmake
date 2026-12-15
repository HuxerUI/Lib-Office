include(FetchContent)
include("${CMAKE_CURRENT_LIST_DIR}/EmbedMicroTeXFonts.cmake")

if (POLICY CMP0135)
    cmake_policy(SET CMP0135 NEW)
endif ()

# Permissive-licensed (MIT / Apache-2.0 / Zlib) private cross-platform dependencies
# supporting macOS, Windows, Linux, iOS, Android, and WebAssembly (ZIP container is provided by HuxerUI::Archive):
# - pugixml v1.15 (MIT): XML 1.0 DOM + XPath + Serialization
# - nlohmann/json v3.12.0 (MIT): RFC 8259 JSON, kept PRIVATE inside src/
# - mbedTLS v3.6.8 LTS (Apache-2.0): mbedcrypto (AES-CBC, SHA-1/256/512, HMAC, Base64) for ECMA-376 encryption
# - stb_image.h / stb_image_write.h (MIT/Public Domain): image decoding for PDF XObjects & PNG slide export
# - HarfBuzz v11.0.1 (MIT): zero-external-dep amalgamated hb + hb-subset for CJK/OTF/TTF PDF font subsetting
# - tinyxml2 v11.0.0 (Zlib): lightweight XML parser required by MicroTeX core
# - MicroTeX (MIT): TeXBox 2D mathematical formula layout engine (platform-agnostic core, custom HuxerUI/PDF backends)
# - PCRE2 v10.49 (BSD-3): UTF-8/UCP regex engine with match/depth ReDoS limits replacing std::regex
# - rapidcsv v9.09 (BSD-3): RFC 4180 CSV/TSV parser with multiline quoted fields and custom delimiters
# - dtl v1.21 (BSD-3): Myers O(ND) diff algorithm for Word document comparison & redlining

FetchContent_Declare(huxerui_office_pugixml
    URL https://github.com/zeux/pugixml/releases/download/v1.15/pugixml-1.15.tar.gz
    URL_HASH SHA256=655ade57fa703fb421c2eb9a0113b5064bddb145d415dd1f88c79353d90d511a
)

FetchContent_Declare(huxerui_office_nlohmann_json
    URL https://github.com/nlohmann/json/releases/download/v3.12.0/json.tar.xz
    URL_HASH SHA256=42f6e95cad6ec532fd372391373363b62a14af6d771056dbfc86160e6dfff7aa
)

FetchContent_Declare(huxerui_office_mbedtls
    URL https://github.com/Mbed-TLS/mbedtls/releases/download/mbedtls-3.6.8/mbedtls-3.6.8.tar.bz2
    URL_HASH SHA256=bc54b818e87f49c0b3281dd85d24adaede0e63b4e822e3fbd49c005a38b9595b
)

FetchContent_Declare(huxerui_office_stb
    URL https://raw.githubusercontent.com/nothings/stb/21866938dc8288aec83f31bb02e655a0d3847cd7/stb_image.h
    URL_HASH SHA256=dfc2aadda6295f67f677587773f25e5bf8c8ad427ed0db7c518525c91e72e020
    DOWNLOAD_NO_EXTRACT TRUE
)

FetchContent_Declare(huxerui_office_stb_write
    URL https://raw.githubusercontent.com/nothings/stb/21866938dc8288aec83f31bb02e655a0d3847cd7/stb_image_write.h
    URL_HASH SHA256=5d89edc8bffd848f3e138b2a1dbec67aadbed591894bde16ade7c83dc233af9b
    DOWNLOAD_NO_EXTRACT TRUE
)

FetchContent_Declare(huxerui_office_harfbuzz
    URL https://github.com/harfbuzz/harfbuzz/releases/download/11.0.1/harfbuzz-11.0.1.tar.xz
    URL_HASH SHA256=4a7890090538136db64742073af4b4d776ab8b50e6855676a8165eb8b7f60b7a
    SOURCE_SUBDIR cmake_amalgamated_only
)

FetchContent_Declare(huxerui_office_tinyxml2
    URL https://github.com/leethomason/tinyxml2/archive/refs/tags/11.0.0.tar.gz
    URL_HASH SHA256=5556deb5081fb246ee92afae73efd943c889cef0cafea92b0b82422d6a18f289
)

FetchContent_Declare(huxerui_office_microtex
    URL https://github.com/NanoMichael/MicroTeX/archive/0e3707f6dafebb121d98b53c64364d16fefe481d.tar.gz
    URL_HASH SHA256=47476269d29c41df322bce6bdd2daa7017cc50b9eda841b2bec1767dba28daa6
    SOURCE_SUBDIR cmake_platform_backend_disabled
)

FetchContent_Declare(huxerui_office_pcre2
    URL https://github.com/PCRE2Project/pcre2/releases/download/pcre2-10.49/pcre2-10.49.tar.bz2
    URL_HASH SHA256=53c156e1ba416a20da8e65395daa132da0d80e76910424caca3fcdae7831d384
)

FetchContent_Declare(huxerui_office_rapidcsv
    URL https://raw.githubusercontent.com/d99kris/rapidcsv/v9.09/src/rapidcsv.h
    URL_HASH SHA256=60f21c769125808bdcb075818c6f12117a5d5f2fc23273a3b320b249f9ec1f95
    DOWNLOAD_NO_EXTRACT TRUE
)

FetchContent_Declare(huxerui_office_dtl
    URL https://github.com/cubicdaiya/dtl/archive/refs/tags/v1.21.tar.gz
    URL_HASH SHA256=90ed2dbf4e6d687737fe25f118bbcb6aed778cecc3f2115d191a032bf8643dbd
    SOURCE_SUBDIR headers_only
)

function(huxerui_office_attach_dependencies target_name)
    set(PUGIXML_BUILD_SHARED_LIBS OFF CACHE BOOL "" FORCE)
    set(PUGIXML_BUILD_TESTS OFF CACHE BOOL "" FORCE)
    set(PUGIXML_INSTALL OFF CACHE BOOL "" FORCE)
    set(JSON_BuildTests OFF CACHE BOOL "" FORCE)
    set(JSON_Install OFF CACHE BOOL "" FORCE)

    set(ENABLE_PROGRAMS OFF CACHE BOOL "" FORCE)
    set(ENABLE_TESTING OFF CACHE BOOL "" FORCE)
    set(USE_SHARED_MBEDTLS_LIBRARY OFF CACHE BOOL "" FORCE)
    set(USE_STATIC_MBEDTLS_LIBRARY ON CACHE BOOL "" FORCE)
    set(MBEDTLS_FATAL_WARNINGS OFF CACHE BOOL "" FORCE)
    set(INSTALL_MBEDTLS_HEADERS OFF CACHE BOOL "" FORCE)

    set(tinyxml2_BUILD_TESTING OFF CACHE BOOL "" FORCE)
    set(PCRE2_BUILD_PCRE2_8 ON CACHE BOOL "" FORCE)
    set(PCRE2_BUILD_PCRE2_16 OFF CACHE BOOL "" FORCE)
    set(PCRE2_BUILD_PCRE2_32 OFF CACHE BOOL "" FORCE)
    set(PCRE2_BUILD_PCRE2GREP OFF CACHE BOOL "" FORCE)
    set(PCRE2_BUILD_TESTS OFF CACHE BOOL "" FORCE)
    set(PCRE2_SUPPORT_JIT OFF CACHE BOOL "" FORCE)
    set(PCRE2_STATIC_PIC ON CACHE BOOL "" FORCE)
    set(BUILD_SHARED_LIBS_SAVED "${BUILD_SHARED_LIBS}")
    set(BUILD_SHARED_LIBS OFF)

    if (NOT TARGET pugixml::static)
        FetchContent_MakeAvailable(huxerui_office_pugixml)
    endif ()
    if (NOT TARGET nlohmann_json::nlohmann_json)
        FetchContent_MakeAvailable(huxerui_office_nlohmann_json)
    endif ()
    if (NOT TARGET mbedcrypto)
        FetchContent_MakeAvailable(huxerui_office_mbedtls)
    endif ()
    if (NOT TARGET tinyxml2::tinyxml2)
        FetchContent_MakeAvailable(huxerui_office_tinyxml2)
    endif ()
    if (NOT TARGET pcre2-8-static)
        FetchContent_MakeAvailable(huxerui_office_pcre2)
    endif ()

    FetchContent_MakeAvailable(huxerui_office_stb)
    FetchContent_MakeAvailable(huxerui_office_stb_write)
    FetchContent_MakeAvailable(huxerui_office_rapidcsv)
    FetchContent_MakeAvailable(huxerui_office_dtl)
    FetchContent_MakeAvailable(huxerui_office_harfbuzz)
    FetchContent_MakeAvailable(huxerui_office_microtex)

    if (DEFINED BUILD_SHARED_LIBS_SAVED AND NOT "${BUILD_SHARED_LIBS_SAVED}" STREQUAL "")
        set(BUILD_SHARED_LIBS "${BUILD_SHARED_LIBS_SAVED}")
    else ()
        unset(BUILD_SHARED_LIBS)
    endif ()

    # Portable zero-dependency HarfBuzz + hb-subset static target (single amalgamated C++ unit)
    if (NOT TARGET huxerui_office_harfbuzz_static)
        add_library(huxerui_office_harfbuzz_static STATIC
            "${huxerui_office_harfbuzz_SOURCE_DIR}/src/harfbuzz-subset.cc"
        )
        set_target_properties(huxerui_office_harfbuzz_static PROPERTIES
            POSITION_INDEPENDENT_CODE ON
            CXX_STANDARD 17
            CXX_EXTENSIONS OFF
        )
        target_compile_definitions(huxerui_office_harfbuzz_static PRIVATE
            HAVE_OT=1
            HAVE_UCDN=1
        )
        target_include_directories(huxerui_office_harfbuzz_static SYSTEM PUBLIC
            "${huxerui_office_harfbuzz_SOURCE_DIR}/src"
        )
        if (MSVC)
            target_compile_options(huxerui_office_harfbuzz_static PRIVATE /bigobj)
        else ()
            target_compile_options(huxerui_office_harfbuzz_static PRIVATE -w)
        endif ()
    endif ()

    # Portable platform-agnostic MicroTeX core static target (no GTK/Cairo/Qt/GDI+/Fontconfig)
    if (NOT TARGET huxerui_office_microtex_static)
        set(_mt "${huxerui_office_microtex_SOURCE_DIR}")
        set(_mt_fonts_cpp "${CMAKE_CURRENT_BINARY_DIR}/generated/microtex_fonts_embedded.cpp")
        huxerui_office_generate_microtex_fonts("${_mt}/res/fonts" "${_mt_fonts_cpp}")

        add_library(huxerui_office_microtex_static STATIC
            "${_mt}/src/atom/atom_basic.cpp"
            "${_mt}/src/atom/atom_char.cpp"
            "${_mt}/src/atom/atom_impl.cpp"
            "${_mt}/src/atom/atom_matrix.cpp"
            "${_mt}/src/atom/atom_row.cpp"
            "${_mt}/src/atom/atom_space.cpp"
            "${_mt}/src/atom/colors_def.cpp"
            "${_mt}/src/atom/unit_conversion.cpp"
            "${_mt}/src/box/box.cpp"
            "${_mt}/src/box/box_factory.cpp"
            "${_mt}/src/box/box_group.cpp"
            "${_mt}/src/box/box_single.cpp"
            "${_mt}/src/core/core.cpp"
            "${_mt}/src/core/formula.cpp"
            "${_mt}/src/core/formula_def.cpp"
            "${_mt}/src/core/glue.cpp"
            "${_mt}/src/core/localized_num.cpp"
            "${_mt}/src/core/macro.cpp"
            "${_mt}/src/core/macro_def.cpp"
            "${_mt}/src/core/macro_impl.cpp"
            "${_mt}/src/core/parser.cpp"
            "${_mt}/src/fonts/alphabet.cpp"
            "${_mt}/src/fonts/font_basic.cpp"
            "${_mt}/src/fonts/font_info.cpp"
            "${_mt}/src/fonts/fonts.cpp"
            "${_mt}/src/utils/string_utils.cpp"
            "${_mt}/src/utils/utf.cpp"
            "${_mt}/src/utils/utils.cpp"
            "${_mt}/src/res/builtin/formula_mappings.res.cpp"
            "${_mt}/src/res/builtin/symbol_mapping.res.cpp"
            "${_mt}/src/res/builtin/tex_param.res.cpp"
            "${_mt}/src/res/builtin/tex_symbols.res.cpp"
            "${_mt}/src/res/font/bi10.def.cpp"
            "${_mt}/src/res/font/bx10.def.cpp"
            "${_mt}/src/res/font/cmbsy10.def.cpp"
            "${_mt}/src/res/font/cmbx10.def.cpp"
            "${_mt}/src/res/font/cmbxti10.def.cpp"
            "${_mt}/src/res/font/cmex10.def.cpp"
            "${_mt}/src/res/font/cmmi10.def.cpp"
            "${_mt}/src/res/font/cmmi10_unchanged.def.cpp"
            "${_mt}/src/res/font/cmmib10.def.cpp"
            "${_mt}/src/res/font/cmmib10_unchanged.def.cpp"
            "${_mt}/src/res/font/cmr10.def.cpp"
            "${_mt}/src/res/font/cmss10.def.cpp"
            "${_mt}/src/res/font/cmssbx10.def.cpp"
            "${_mt}/src/res/font/cmssi10.def.cpp"
            "${_mt}/src/res/font/cmsy10.def.cpp"
            "${_mt}/src/res/font/cmti10.def.cpp"
            "${_mt}/src/res/font/cmti10_unchanged.def.cpp"
            "${_mt}/src/res/font/cmtt10.def.cpp"
            "${_mt}/src/res/font/dsrom10.def.cpp"
            "${_mt}/src/res/font/eufb10.def.cpp"
            "${_mt}/src/res/font/eufm10.def.cpp"
            "${_mt}/src/res/font/i10.def.cpp"
            "${_mt}/src/res/font/moustache.def.cpp"
            "${_mt}/src/res/font/msam10.def.cpp"
            "${_mt}/src/res/font/msbm10.def.cpp"
            "${_mt}/src/res/font/r10.def.cpp"
            "${_mt}/src/res/font/r10_unchanged.def.cpp"
            "${_mt}/src/res/font/rsfs10.def.cpp"
            "${_mt}/src/res/font/sb10.def.cpp"
            "${_mt}/src/res/font/sbi10.def.cpp"
            "${_mt}/src/res/font/si10.def.cpp"
            "${_mt}/src/res/font/special.def.cpp"
            "${_mt}/src/res/font/ss10.def.cpp"
            "${_mt}/src/res/font/stmary10.def.cpp"
            "${_mt}/src/res/font/tt10.def.cpp"
            "${_mt}/src/res/parser/font_parser.cpp"
            "${_mt}/src/res/parser/formula_parser.cpp"
            "${_mt}/src/res/reg/builtin_font_reg.cpp"
            "${_mt}/src/res/reg/builtin_syms_reg.cpp"
            "${_mt}/src/res/sym/amsfonts.def.cpp"
            "${_mt}/src/res/sym/amssymb.def.cpp"
            "${_mt}/src/res/sym/base.def.cpp"
            "${_mt}/src/res/sym/stmaryrd.def.cpp"
            "${_mt}/src/res/sym/symspecial.def.cpp"
            "${_mt}/src/latex.cpp"
            "${_mt}/src/render.cpp"
            "${_mt_fonts_cpp}"
        )
        set_target_properties(huxerui_office_microtex_static PROPERTIES
            POSITION_INDEPENDENT_CODE ON
            CXX_STANDARD 20
            CXX_EXTENSIONS OFF
        )
        target_include_directories(huxerui_office_microtex_static SYSTEM PUBLIC "${_mt}/src")
        target_link_libraries(huxerui_office_microtex_static PRIVATE tinyxml2::tinyxml2)
        if (MSVC)
            target_compile_options(huxerui_office_microtex_static PRIVATE /utf-8 /W0)
        else ()
            target_compile_options(huxerui_office_microtex_static PRIVATE -w)
        endif ()
    endif ()

    target_include_directories(${target_name} SYSTEM PRIVATE
        "${huxerui_office_stb_SOURCE_DIR}"
        "${huxerui_office_stb_write_SOURCE_DIR}"
        "${huxerui_office_rapidcsv_SOURCE_DIR}"
        "${huxerui_office_dtl_SOURCE_DIR}"
    )
    target_link_libraries(${target_name} PRIVATE
        pugixml::static
        nlohmann_json::nlohmann_json
        mbedcrypto
        pcre2-8-static
        huxerui_office_harfbuzz_static
        huxerui_office_microtex_static
    )
endfunction()
