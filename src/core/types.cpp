#include <huxerui/office/types.h>

namespace huxerui::office {

std::string_view FormatName(DocumentFormat format) noexcept {
  switch (format) {
    case DocumentFormat::Docx: return "docx";
    case DocumentFormat::Xlsx: return "xlsx";
    case DocumentFormat::Pptx: return "pptx";
    case DocumentFormat::Unknown: return "unknown";
  }
  return "unknown";
}

std::string_view ProducerName(DocumentProducer producer) noexcept {
  switch (producer) {
    case DocumentProducer::MicrosoftOffice: return "Microsoft Office";
    case DocumentProducer::WpsOffice: return "WPS Office";
    case DocumentProducer::LibreOffice: return "LibreOffice";
    case DocumentProducer::GoogleDocs: return "Google Docs";
    case DocumentProducer::AppleIWork: return "Apple iWork";
    case DocumentProducer::LibOffice: return "HuxerUI Lib-Office";
    case DocumentProducer::Unknown: return "Unknown";
  }
  return "Unknown";
}

std::string_view ErrorCodeName(OfficeErrorCode code) noexcept {
  switch (code) {
    case OfficeErrorCode::InvalidArgument: return "InvalidArgument";
    case OfficeErrorCode::FileNotFound: return "FileNotFound";
    case OfficeErrorCode::IoError: return "IoError";
    case OfficeErrorCode::InvalidArchive: return "InvalidArchive";
    case OfficeErrorCode::UnsupportedCompression: return "UnsupportedCompression";
    case OfficeErrorCode::EncryptedDocument: return "EncryptedDocument";
    case OfficeErrorCode::LegacyBinaryFormat: return "LegacyBinaryFormat";
    case OfficeErrorCode::UnsupportedFormat: return "UnsupportedFormat";
    case OfficeErrorCode::InvalidXml: return "InvalidXml";
    case OfficeErrorCode::MissingRequiredPart: return "MissingRequiredPart";
    case OfficeErrorCode::LimitExceeded: return "LimitExceeded";
    case OfficeErrorCode::SerializationError: return "SerializationError";
  }
  return "Unknown";
}

} // namespace huxerui::office
