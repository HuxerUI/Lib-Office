#pragma once

#include <pugixml.hpp>

#include <optional>
#include <string>
#include <string_view>

#include <huxerui/office/types.h>

namespace huxerui::office::internal {

inline std::string_view XmlLocalName(std::string_view qname) noexcept {
  const std::size_t colon = qname.find(':');
  return colon == std::string_view::npos ? qname : qname.substr(colon + 1);
}

inline std::string_view XmlPrefix(std::string_view qname) noexcept {
  const std::size_t colon = qname.find(':');
  return colon == std::string_view::npos ? std::string_view{} : qname.substr(0, colon);
}

inline std::string_view NodeLocalName(const pugi::xml_node& node) noexcept {
  return XmlLocalName(node.name());
}

inline pugi::xml_node FindChildLocal(const pugi::xml_node& parent, std::string_view local) noexcept {
  for (pugi::xml_node child : parent.children()) {
    if (child.type() == pugi::node_element && NodeLocalName(child) == local) {
      return child;
    }
  }
  return {};
}

inline pugi::xml_node FindDescendantLocal(const pugi::xml_node& node, std::string_view local) noexcept {
  if (node.type() == pugi::node_element && NodeLocalName(node) == local) {
    return node;
  }
  for (pugi::xml_node child : node.children()) {
    if (child.type() == pugi::node_element) {
      if (auto found = FindDescendantLocal(child, local)) {
        return found;
      }
    }
  }
  return {};
}

inline std::optional<std::string_view> AttrLocal(const pugi::xml_node& node,
                                                 std::string_view local) noexcept {
  for (pugi::xml_attribute attr : node.attributes()) {
    if (XmlLocalName(attr.name()) == local) {
      return std::string_view(attr.value());
    }
  }
  return std::nullopt;
}

inline std::optional<std::string_view> AttrRelId(const pugi::xml_node& node) noexcept {
  // Prefer prefixed r:id (essential for PPTX <p:sldId id="256" r:id="rId1"/>)
  for (pugi::xml_attribute attr : node.attributes()) {
    const std::string_view qn(attr.name());
    if (XmlLocalName(qn) == "id" && !XmlPrefix(qn).empty()) {
      return std::string_view(attr.value());
    }
  }
  return AttrLocal(node, "id");
}

inline void CollectInnerText(const pugi::xml_node& node, std::string& out) {
  for (pugi::xml_node child : node.children()) {
    if (child.type() == pugi::node_pcdata || child.type() == pugi::node_cdata) {
      out.append(child.value());
    } else if (child.type() == pugi::node_element) {
      CollectInnerText(child, out);
    }
  }
}

inline std::string InnerText(const pugi::xml_node& node) {
  std::string out;
  CollectInnerText(node, out);
  return out;
}

inline OfficeResult<pugi::xml_document> LoadXmlDocument(std::string_view raw_bytes,
                                                        std::string_view part_path) {
  pugi::xml_document doc;
  // parse_ws_pcdata_single preserves spaces inside <w:t xml:space="preserve"> </w:t>!
  const unsigned int flags = pugi::parse_default | pugi::parse_ws_pcdata_single;
  const pugi::xml_parse_result res = doc.load_buffer(raw_bytes.data(), raw_bytes.size(), flags);
  if (!res) {
    return OfficeResult<pugi::xml_document>::Failure(
        {OfficeErrorCode::InvalidXml,
         std::string("XML parse error: ") + res.description(),
         std::string(part_path), std::nullopt});
  }
  return OfficeResult<pugi::xml_document>::Success(std::move(doc));
}

} // namespace huxerui::office::internal
