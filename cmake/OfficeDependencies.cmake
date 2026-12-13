include(FetchContent)

if (POLICY CMP0135)
    cmake_policy(SET CMP0135 NEW)
endif ()

# MIT-licensed private OOXML XML/JSON dependencies (ZIP container is provided by HuxerUI::Archive):
# - pugixml v1.15 (XML 1.0 DOM + XPath + Serialization)
# - nlohmann/json v3.12.0 (RFC 8259 JSON, kept PRIVATE inside src/)

FetchContent_Declare(huxerui_office_pugixml
    URL https://github.com/zeux/pugixml/releases/download/v1.15/pugixml-1.15.tar.gz
    URL_HASH SHA256=655ade57fa703fb421c2eb9a0113b5064bddb145d415dd1f88c79353d90d511a
)

FetchContent_Declare(huxerui_office_nlohmann_json
    URL https://github.com/nlohmann/json/releases/download/v3.12.0/json.tar.xz
    URL_HASH SHA256=42f6e95cad6ec532fd372391373363b62a14af6d771056dbfc86160e6dfff7aa
)

function(huxerui_office_attach_dependencies target_name)
    set(PUGIXML_BUILD_SHARED_LIBS OFF CACHE BOOL "" FORCE)
    set(PUGIXML_BUILD_TESTS OFF CACHE BOOL "" FORCE)
    set(PUGIXML_INSTALL OFF CACHE BOOL "" FORCE)
    set(JSON_BuildTests OFF CACHE BOOL "" FORCE)
    set(JSON_Install OFF CACHE BOOL "" FORCE)

    if (NOT TARGET pugixml::static)
        FetchContent_MakeAvailable(huxerui_office_pugixml)
    endif ()
    if (NOT TARGET nlohmann_json::nlohmann_json)
        FetchContent_MakeAvailable(huxerui_office_nlohmann_json)
    endif ()

    target_link_libraries(${target_name} PRIVATE
        pugixml::static
        nlohmann_json::nlohmann_json
    )
endfunction()
