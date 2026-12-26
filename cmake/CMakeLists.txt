cmake_minimum_required(VERSION 3.20)
project(huxerui_office_dependencies LANGUAGES CXX)

include(FetchContent)
include("${CMAKE_CURRENT_LIST_DIR}/EmbedMicroTeXFonts.cmake")

if (POLICY CMP0135)
    cmake_policy(SET CMP0135 NEW)
endif ()

# Builds only the third-party components not supplied directly by mcpp-index compat.* packages:
# - HarfBuzz v11.0.1 amalgamated hb + hb-subset static library
# - MicroTeX platform-agnostic core + embedded Computer Modern / AMS math fonts
# - stb_image.h / stb_image_write.h headers (Lib-Office compiles STB_IMAGE*_IMPLEMENTATION in src/output/)
# - dtl v1.21 headers (Myers diff)
# tinyxml2 v11.0.0 is fetched header-only here so MicroTeX compiles while compat.tinyxml2 supplies the library.

FetchContent_Declare(huxerui_office_harfbuzz
    URL https://github.com/harfbuzz/harfbuzz/releases/download/11.0.1/harfbuzz-11.0.1.tar.xz
    URL_HASH SHA256=4a7890090538136db64742073af4b4d776ab8b50e6855676a8165eb8b7f60b7a
    SOURCE_SUBDIR cmake_amalgamated_only
)

FetchContent_Declare(huxerui_office_tinyxml2
    URL https://github.com/leethomason/tinyxml2/archive/refs/tags/11.0.0.tar.gz
    URL_HASH SHA256=5556deb5081fb246ee92afae73efd943c889cef0cafea92b0b82422d6a18f289
    SOURCE_SUBDIR headers_only
)

FetchContent_Declare(huxerui_office_microtex
    URL https://github.com/NanoMichael/MicroTeX/archive/0e3707f6dafebb121d98b53c64364d16fefe481d.tar.gz
    URL_HASH SHA256=47476269d29c41df322bce6bdd2daa7017cc50b9eda841b2bec1767dba28daa6
    SOURCE_SUBDIR cmake_platform_backend_disabled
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

FetchContent_Declare(huxerui_office_dtl
    URL https://github.com/cubicdaiya/dtl/archive/refs/tags/v1.21.tar.gz
    URL_HASH SHA256=90ed2dbf4e6d687737fe25f118bbcb6aed778cecc3f2115d191a032bf8643dbd
    SOURCE_SUBDIR headers_only
)

FetchContent_MakeAvailable(
    huxerui_office_harfbuzz
    huxerui_office_tinyxml2
    huxerui_office_microtex
    huxerui_office_stb
    huxerui_office_stb_write
    huxerui_office_dtl
)

function(install_office_dependency target name)
    set_target_properties(${target} PROPERTIES
            OUTPUT_NAME "huxerui_office_dep_${name}"
            ARCHIVE_OUTPUT_NAME "huxerui_office_dep_${name}"
            PREFIX "${CMAKE_STATIC_LIBRARY_PREFIX}"
            DEBUG_POSTFIX "")
    foreach(configuration IN ITEMS RELEASE DEBUG MINSIZEREL RELWITHDEBINFO)
        set_target_properties(${target} PROPERTIES
                ARCHIVE_OUTPUT_NAME_${configuration} "huxerui_office_dep_${name}"
                OUTPUT_NAME_${configuration} "huxerui_office_dep_${name}")
    endforeach ()
    install(TARGETS ${target} ARCHIVE DESTINATION lib)
endfunction()

# Amalgamated HarfBuzz + hb-subset static library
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
install_office_dependency(huxerui_office_harfbuzz_static harfbuzz)
install(DIRECTORY "${huxerui_office_harfbuzz_SOURCE_DIR}/src/"
        DESTINATION include
        FILES_MATCHING PATTERN "hb*.h")

# Platform-agnostic MicroTeX core + embedded fonts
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
target_include_directories(huxerui_office_microtex_static SYSTEM PRIVATE
    "${_mt}/src"
    "${huxerui_office_tinyxml2_SOURCE_DIR}"
)
if (MSVC)
    target_compile_options(huxerui_office_microtex_static PRIVATE /utf-8 /W0)
else ()
    target_compile_options(huxerui_office_microtex_static PRIVATE -w)
endif ()
install_office_dependency(huxerui_office_microtex_static microtex)
install(DIRECTORY "${_mt}/src/"
        DESTINATION include
        FILES_MATCHING PATTERN "*.h")

# Header-only stb and dtl
install(FILES
        "${huxerui_office_stb_SOURCE_DIR}/stb_image.h"
        "${huxerui_office_stb_write_SOURCE_DIR}/stb_image_write.h"
        DESTINATION include)
install(DIRECTORY "${huxerui_office_dtl_SOURCE_DIR}/dtl"
        DESTINATION include
        FILES_MATCHING PATTERN "*.hpp")
