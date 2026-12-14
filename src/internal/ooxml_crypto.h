#pragma once

#include <span>
#include <string_view>

#include <huxerui/data.h>
#include <huxerui/office/types.h>

namespace huxerui::office::internal {

/// @brief Encrypts an OOXML ZIP payload into an ECMA-376 Agile Encrypted OLE2 CFBF container (AES-256-CBC + SHA-512).
OfficeResult<Bytes> EncryptOoxmlPackage(std::span<const std::byte> zip_bytes,
                                        std::string_view password);

/// @brief Decrypts an ECMA-376 Agile Encrypted OLE2 CFBF container using password into raw OOXML ZIP bytes.
OfficeResult<Bytes> DecryptOoxmlPackage(std::span<const std::byte> ole2_bytes,
                                        std::string_view password);

} // namespace huxerui::office::internal
