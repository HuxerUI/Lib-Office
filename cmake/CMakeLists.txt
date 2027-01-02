cmake_minimum_required(VERSION 3.20)
project(huxerui_office_dependencies LANGUAGES C CXX)

include(OfficeDependencies.cmake)
huxerui_office_prepare_common_dependencies()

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

install_office_dependency(huxerui_office_harfbuzz_static harfbuzz)
install_office_dependency(huxerui_office_microtex_static microtex)
install_office_dependency(tinyxml2 tinyxml2)
install_office_dependency(pcre2-8-static pcre2)

foreach(dep IN ITEMS harfbuzz microtex stb stb_write rapidcsv dtl)
    FetchContent_GetProperties(huxerui_office_${dep})
endforeach ()

install(DIRECTORY "${huxerui_office_harfbuzz_SOURCE_DIR}/src/"
        DESTINATION include FILES_MATCHING PATTERN "hb*.h")
install(DIRECTORY "${huxerui_office_microtex_SOURCE_DIR}/src/"
        DESTINATION include FILES_MATCHING PATTERN "*.h")
install(FILES
        "${huxerui_office_rapidcsv_SOURCE_DIR}/rapidcsv.h"
        "${huxerui_office_stb_SOURCE_DIR}/stb_image.h"
        "${huxerui_office_stb_write_SOURCE_DIR}/stb_image_write.h"
        DESTINATION include)
install(DIRECTORY "${huxerui_office_dtl_SOURCE_DIR}/dtl"
        DESTINATION include FILES_MATCHING PATTERN "*.hpp")
