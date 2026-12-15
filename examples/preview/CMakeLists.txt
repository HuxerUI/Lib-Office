cmake_minimum_required(VERSION 3.20)

# CMake initializes Apple deployment defaults during the first project() call.
# Explicit settings and toolchains retain ownership of their target platform.
if (CMAKE_HOST_APPLE AND (NOT CMAKE_SYSTEM_NAME OR CMAKE_SYSTEM_NAME STREQUAL "Darwin")
        AND NOT CMAKE_TOOLCHAIN_FILE AND "$ENV{CMAKE_TOOLCHAIN_FILE}" STREQUAL ""
        AND NOT DEFINED CMAKE_OSX_DEPLOYMENT_TARGET AND "$ENV{MACOSX_DEPLOYMENT_TARGET}" STREQUAL "")
    set(CMAKE_OSX_DEPLOYMENT_TARGET "12.0" CACHE STRING "Minimum macOS deployment target")
endif ()

set(OFFICE_PREVIEW_VERSION "$ENV{HUXERUI_OFFICE_PREVIEW_VERSION}")
if (OFFICE_PREVIEW_VERSION STREQUAL "")
    set(OFFICE_PREVIEW_VERSION 0.2.0)
endif ()
project(example_office VERSION ${OFFICE_PREVIEW_VERSION} LANGUAGES NONE)

include("${CMAKE_CURRENT_SOURCE_DIR}/HuxerUIProject.cmake")
if (HUXERUI_PROJECT_PLAN_ONLY)
    return()
endif ()

file(GLOB_RECURSE APP_SOURCE_FILES CONFIGURE_DEPENDS
        "${CMAKE_CURRENT_SOURCE_DIR}/src/*.cpp"
        "${CMAKE_CURRENT_SOURCE_DIR}/src/*.cc"
        "${CMAKE_CURRENT_SOURCE_DIR}/src/*.cxx"
)
if (NOT HUXERUI_LIBRARY_GRAPH_ONLY)
    if (WIN32)
        list(APPEND APP_SOURCE_FILES "${CMAKE_CURRENT_SOURCE_DIR}/platform/windows/main.cpp")
    elseif (APPLE AND NOT IOS)
        list(APPEND APP_SOURCE_FILES "${CMAKE_CURRENT_SOURCE_DIR}/platform/macos/main.cpp")
    elseif (CMAKE_SYSTEM_NAME STREQUAL "Linux")
        list(APPEND APP_SOURCE_FILES "${CMAKE_CURRENT_SOURCE_DIR}/platform/linux/main.cpp")
    endif ()
endif ()

if (COMMAND huxerui_add_resources)
    huxerui_add_app(example_office
            SOURCES
                ${APP_SOURCE_FILES}
            ${HUXERUI_APP_RESOURCE_OUTPUT_ARGUMENTS}
            BUNDLE_NAME
                "Office Preview"
            BUNDLE_IDENTIFIER
                "org.huxerui.lib.office.preview"
    )
    if (NOT HUXERUI_LIBRARY_GRAPH_ONLY)
        huxerui_add_resources(example_office
                ROOT
                    resources
                NAMESPACE
                    app
        )
    endif ()
else ()
    huxerui_add_app(example_office
            SOURCES
                ${APP_SOURCE_FILES}
            RESOURCES
                resources
            RESOURCE_NAMESPACE
                app
            ${HUXERUI_APP_RESOURCE_OUTPUT_ARGUMENTS}
            BUNDLE_NAME
                "Office Preview"
            BUNDLE_IDENTIFIER
                "org.huxerui.lib.office.preview"
    )
endif ()

huxerui_configure_project_app(example_office)

huxerui_use_library(example_office
        TARGET HuxerUI::Office
        PATH "${CMAKE_CURRENT_SOURCE_DIR}/../.."
)
