cmake_minimum_required(VERSION 3.20)

# CMake initializes Apple deployment defaults during the first project() call.
# Explicit settings and toolchains retain ownership of their target platform.
if (CMAKE_HOST_APPLE AND (NOT CMAKE_SYSTEM_NAME OR CMAKE_SYSTEM_NAME STREQUAL "Darwin")
        AND NOT CMAKE_TOOLCHAIN_FILE AND "$ENV{CMAKE_TOOLCHAIN_FILE}" STREQUAL ""
        AND NOT DEFINED CMAKE_OSX_DEPLOYMENT_TARGET AND "$ENV{MACOSX_DEPLOYMENT_TARGET}" STREQUAL "")
    set(CMAKE_OSX_DEPLOYMENT_TARGET "12.0" CACHE STRING "Minimum macOS deployment target")
endif ()

project(office VERSION 0.3.0 LANGUAGES NONE)

if (CMAKE_SOURCE_DIR STREQUAL CMAKE_CURRENT_SOURCE_DIR AND NOT CMAKE_CROSSCOMPILING
        AND NOT HUXERUI_PROJECT_PLAN_ONLY AND NOT HUXERUI_LIBRARY_GRAPH_ONLY)
    if ((NOT DEFINED BUILD_TESTING OR BUILD_TESTING) AND NOT DEFINED HUXERUI_BUILD_TESTING_LIBRARY)
        set(HUXERUI_BUILD_TESTING_LIBRARY ON)
    endif ()
endif ()

include("${CMAKE_CURRENT_SOURCE_DIR}/HuxerUIProject.cmake")

file(GLOB_RECURSE LIBRARY_SOURCE_FILES CONFIGURE_DEPENDS
        "${CMAKE_CURRENT_SOURCE_DIR}/src/*.cpp"
        "${CMAKE_CURRENT_SOURCE_DIR}/src/*.cc"
        "${CMAKE_CURRENT_SOURCE_DIR}/src/*.cxx"
)

huxerui_add_library(huxerui_office
        SOURCES
            ${LIBRARY_SOURCE_FILES}
        PUBLIC_INCLUDES
            "$<BUILD_INTERFACE:${CMAKE_CURRENT_SOURCE_DIR}/include>"
            "$<INSTALL_INTERFACE:include>"
)

add_library(HuxerUI::Office ALIAS huxerui_office)

huxerui_add_resources(huxerui_office
        ROOT resources
        NAMESPACE huxerui_office
)

# Reuse HuxerUI::Archive (pinned remote commit with O(1) indexed ZIP, memory/stream I/O, and entry streams).
if (NOT TARGET HuxerUI::Archive)
    # Keep default build lean (ZIP only) unless the consuming app already configured Lib-Archive options.
    set(HUXERUI_ARCHIVE_ENABLE_ZIP ON CACHE BOOL "Enable ZIP archive format in Lib-Archive")
    set(HUXERUI_ARCHIVE_ENABLE_TAR OFF CACHE BOOL "Enable TAR archive format in Lib-Archive")
    set(HUXERUI_ARCHIVE_ENABLE_GZIP OFF CACHE BOOL "Enable gzip compression in Lib-Archive")
    set(HUXERUI_ARCHIVE_ENABLE_ZSTD OFF CACHE BOOL "Enable Zstandard compression in Lib-Archive")
    huxerui_use_library(huxerui_office
            TARGET HuxerUI::Archive
            URL "https://github.com/HuxerUI/Lib-Archive.git"
            COMMIT "4029f14a25294cc371d315767297dea4e65cd416"
    )
else ()
    huxerui_use_library(huxerui_office TARGET HuxerUI::Archive)
endif ()

# Reuse HuxerUI::Print (pinned remote commit for cross-platform PrintableDocument system printing).
if (NOT TARGET HuxerUI::Print)
    huxerui_use_library(huxerui_office
            TARGET HuxerUI::Print
            URL "https://github.com/HuxerUI/Lib-Print.git"
            COMMIT "64b229053c037fe88a51134007a0b4ff6799da70"
    )
else ()
    huxerui_use_library(huxerui_office TARGET HuxerUI::Print)
endif ()

# ChartPainter shares the same offscreen rendering path across all document views.
if (NOT TARGET HuxerUI::Charts)
    huxerui_use_library(huxerui_office
            TARGET HuxerUI::Charts
            URL "https://github.com/HuxerUI/Lib-Charts.git"
            COMMIT "d6306b2eef8b39add9b964452e2a7f02e558537e"
    )
else ()
    huxerui_use_library(huxerui_office TARGET HuxerUI::Charts)
endif ()

# Reuse HuxerUI::Markdown (pinned remote commit for native Markdown rendering in the Office Inspector).
if (NOT TARGET HuxerUI::Markdown)
    set(HUXERUI_MARKDOWN_BUILD_TESTS OFF CACHE BOOL "Build Markdown tests")
    set(HUXERUI_MARKDOWN_BUILD_EXAMPLES OFF CACHE BOOL "Build Markdown examples")
    huxerui_use_library(huxerui_office
            TARGET HuxerUI::Markdown
            URL "https://github.com/HuxerUI/Lib-Markdown.git"
            COMMIT "f1984ad166b187d7c4911860d3dfb51413afd703"
    )
else ()
    huxerui_use_library(huxerui_office TARGET HuxerUI::Markdown)
endif ()

# Reuse HuxerUI::Media (pinned remote commit for cross-platform embedded video playback in Word and PPT).
if (NOT TARGET HuxerUI::Media)
    huxerui_use_library(huxerui_office
            TARGET HuxerUI::Media
            URL "https://github.com/HuxerUI/Lib-Media.git"
            COMMIT "331d4ca0931e06fbe393d073ac0443c199838a7e"
    )
else ()
    huxerui_use_library(huxerui_office TARGET HuxerUI::Media)
endif ()

if (HUXERUI_LIBRARY_GRAPH_ONLY)
    return()
endif ()

include("${CMAKE_CURRENT_SOURCE_DIR}/cmake/OfficeDependencies.cmake")

set_target_properties(huxerui_office PROPERTIES
        CXX_EXTENSIONS OFF
        POSITION_INDEPENDENT_CODE ON
)
target_compile_features(huxerui_office PUBLIC cxx_std_20)
target_link_libraries(huxerui_office PUBLIC HuxerUI::Print HuxerUI::Media PRIVATE HuxerUI::Charts HuxerUI::Markdown)
if (TARGET zlibstatic)
    target_link_libraries(huxerui_office PRIVATE zlibstatic)
elseif (TARGET ZLIB::ZLIB)
    target_link_libraries(huxerui_office PRIVATE ZLIB::ZLIB)
endif ()
target_include_directories(huxerui_office PRIVATE
        "${CMAKE_CURRENT_SOURCE_DIR}/src"
)
huxerui_office_attach_dependencies(huxerui_office)

target_compile_options(huxerui_office PRIVATE
        "$<$<CXX_COMPILER_ID:MSVC>:/utf-8;/W4;/permissive->"
        "$<$<NOT:$<CXX_COMPILER_ID:MSVC>>:-Wall;-Wextra;-Wpedantic>"
)

if (CMAKE_SOURCE_DIR STREQUAL CMAKE_CURRENT_SOURCE_DIR AND NOT CMAKE_CROSSCOMPILING)
    include(CTest)
    if (BUILD_TESTING)
        FetchContent_Declare(huxerui_office_catch2
                URL https://github.com/catchorg/Catch2/archive/refs/tags/v3.8.1.tar.gz
                URL_HASH SHA256=18b3f70ac80fccc340d8c6ff0f339b2ae64944782f8d2fca2bd705cf47cadb79
                DOWNLOAD_EXTRACT_TIMESTAMP TRUE
        )
        if (NOT TARGET Catch2::Catch2WithMain)
            FetchContent_MakeAvailable(huxerui_office_catch2)
        endif ()

        add_executable(huxerui_office_tests
                tests/office_test.cpp
                tests/export_test.cpp
                tests/search_test.cpp
                tests/word_feature_test.cpp
                tests/spreadsheet_feature_test.cpp
                tests/presentation_feature_test.cpp
                tests/scenarios/slides.cpp
                tests/scenarios/workbook.cpp
                tests/scenarios/packages.cpp
                tests/scenarios/sessions.cpp
                tests/scenarios/word.cpp
                tests/scenarios/output.cpp
                tests/shell_feature_test.cpp)
        target_compile_features(huxerui_office_tests PRIVATE cxx_std_20)
        target_include_directories(huxerui_office_tests PRIVATE "${CMAKE_CURRENT_SOURCE_DIR}/src")
        target_link_libraries(huxerui_office_tests PRIVATE HuxerUI::Office HuxerUI::huxerui_static Catch2::Catch2WithMain)
        target_compile_options(huxerui_office_tests PRIVATE
                "$<$<CXX_COMPILER_ID:MSVC>:/utf-8;/W4;/permissive-;/wd5030>"
                "$<$<NOT:$<CXX_COMPILER_ID:MSVC>>:-Wall;-Wextra;-Wpedantic>"
        )
        add_test(NAME huxerui_office_tests COMMAND huxerui_office_tests)

        add_executable(huxerui_office_compat_tests
                tests/compat/docx_compat_corpus.cpp
                tests/compat/xlsx_compat_corpus.cpp
                tests/compat/pptx_compat_corpus.cpp
                tests/compat/adversarial_fuzz_corpus.cpp
                tests/compat/layout_microtex_concurrency_corpus.cpp
                tests/compat/golden_fixtures_corpus.cpp)
        target_compile_features(huxerui_office_compat_tests PRIVATE cxx_std_20)
        target_include_directories(huxerui_office_compat_tests PRIVATE "${CMAKE_CURRENT_SOURCE_DIR}/src")
        target_compile_definitions(huxerui_office_compat_tests PRIVATE
                OFFICE_COMPAT_FIXTURES_DIR="${CMAKE_CURRENT_SOURCE_DIR}/tests/fixtures")
        target_link_libraries(huxerui_office_compat_tests PRIVATE HuxerUI::Office HuxerUI::huxerui_static Catch2::Catch2WithMain)
        target_compile_options(huxerui_office_compat_tests PRIVATE
                "$<$<CXX_COMPILER_ID:MSVC>:/utf-8;/W4;/permissive-;/wd5030>"
                "$<$<NOT:$<CXX_COMPILER_ID:MSVC>>:-Wall;-Wextra;-Wpedantic>"
        )
        add_test(NAME huxerui_office_compat_tests COMMAND huxerui_office_compat_tests)

        if (NOT TARGET HuxerUI::testing AND HuxerUI_DIR)
            find_package(HuxerUI CONFIG QUIET COMPONENTS static testing)
        endif ()
        if (TARGET HuxerUI::testing)
            add_executable(huxerui_office_event_tests
                    # Only the example components need code generation. Test fixtures create their own UI roots.
                    "$<BUILD_INTERFACE:${CMAKE_CURRENT_SOURCE_DIR}/tests/events_test.cpp>"
                    "$<BUILD_INTERFACE:${CMAKE_CURRENT_SOURCE_DIR}/tests/clear_office_test.cpp>"
                    "$<BUILD_INTERFACE:${CMAKE_CURRENT_SOURCE_DIR}/tests/scenarios/file_actions.cpp>"
                    examples/clear_office/src/workspace.cpp
                    examples/clear_office/src/dialogs.cpp
                    examples/clear_office/src/title_bar.cpp
                    examples/clear_office/src/document_actions.cpp
                    examples/clear_office/src/document_session.cpp
                    examples/clear_office/src/demo/word.cpp
                    examples/clear_office/src/demo/spreadsheet.cpp
                    examples/clear_office/src/demo/presentation.cpp)
            target_include_directories(huxerui_office_event_tests PRIVATE examples/clear_office/src)
            # The SDK's provider factory is only available in a source SDK.
            if (EXISTS "${HUXERUI_HOME}/src/io/file_internal.h")
                target_include_directories(huxerui_office_event_tests PRIVATE "${HUXERUI_HOME}/src/io")
                target_compile_definitions(huxerui_office_event_tests PRIVATE OFFICE_TEST_FILE_PROVIDER=1)
            endif ()
            huxerui_enable_codegen(huxerui_office_event_tests)
            huxerui_add_resources(huxerui_office_event_tests ROOT examples/clear_office/resources NAMESPACE app)
            target_include_directories(huxerui_office_event_tests PRIVATE "${CMAKE_CURRENT_SOURCE_DIR}/src")
            huxerui_use_library(huxerui_office_event_tests TARGET HuxerUI::Office)
            target_link_libraries(huxerui_office_event_tests PRIVATE HuxerUI::huxerui_static HuxerUI::testing Catch2::Catch2WithMain)
            # The native selection menu reads the SDK strings from the same package as the Office UI.
            get_target_property(office_sdk_resources HuxerUI::huxerui_static HUXERUI_RESOURCE_PACKAGE)
            set_property(TARGET huxerui_office_event_tests APPEND PROPERTY HUXERUI_RESOURCE_PACKAGE_INPUTS
                    "${office_sdk_resources}")
            target_compile_definitions(huxerui_office_event_tests PRIVATE
                    OFFICE_TEST_RESOURCES="$<TARGET_PROPERTY:huxerui_office_event_tests,HUXERUI_RESOURCE_PACKAGE>")
            target_compile_options(huxerui_office_event_tests PRIVATE "$<$<CXX_COMPILER_ID:MSVC>:/utf-8>")
            add_test(NAME huxerui_office_event_tests COMMAND huxerui_office_event_tests)
        endif ()
    endif ()
endif ()
