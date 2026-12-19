#pragma once

#include <span>
#include <string_view>

#include <huxerui/data.h>
#include <huxerui/office/types.h>

namespace huxerui::office::internal {

/// @brief Encrypts an OOXML ZIP payload into an ECMA-376 Agile Encrypted OLE2 CFBF container (AES-256-CBC + SHA-512).
OfficeResult<Bytes> EncryptOoxmlPackage(std::span<const std::byte> zip_bytes,
                                        std::string_view password);

/// @brief Encrypts an OOXML ZIP payload into an ECMA-376 Standard Encrypted OLE2 CFBF container (3.2/4.2 AES-ECB + SHA-1).
OfficeResult<Bytes> EncryptOoxmlPackageStandard(std::span<const std::byte> zip_bytes,
                                                std::string_view password,
                                                std::uint32_t key_bits = 128);

/// @brief Decrypts an ECMA-376 Agile (4.4) or Standard (2.2/3.2/4.2) Encrypted OLE2 CFBF container into raw OOXML ZIP bytes.
OfficeResult<Bytes> DecryptOoxmlPackage(std::span<const std::byte> ole2_bytes,
                                        std::string_view password);

} // namespace huxerui::office::internal
