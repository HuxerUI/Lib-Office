#include <huxerui/office/package.h>

#include "internal/format_parsers.h"
#include "internal/opc.h"
#include "internal/zip.h"

namespace huxerui::office {

namespace {

OfficeError MapIoError(const huxerui::IoError& err) {
  OfficeErrorCode code = OfficeErrorCode::IoError;
  if (err.code == huxerui::IoErrorCode::NotFound) code = OfficeErrorCode::FileNotFound;
  else if (err.code == huxerui::IoErrorCode::TooLarge) code = OfficeErrorCode::LimitExceeded;
  return OfficeError{code, err.message, {}, err};
}

} // namespace

WordReader::WordReader(std::shared_ptr<internal::PackageState> state) : state_(std::move(state)) {}
WordReader::WordReader(WordReader&&) noexcept = default;
WordReader& WordReader::operator=(WordReader&&) noexcept = default;
WordReader::~WordReader() = default;

OfficeResult<void> WordReader::StreamBlocks(std::function<bool(const DocumentBlock&)> on_block) const {
  return internal::StreamDocxBlocks(*state_, std::move(on_block));
}

OfficePackage::OfficePackage(std::shared_ptr<internal::PackageState> state)
    : state_(std::move(state)) {}
OfficePackage::OfficePackage(OfficePackage&&) noexcept = default;
OfficePackage& OfficePackage::operator=(OfficePackage&&) noexcept = default;
OfficePackage::~OfficePackage() = default;

ProbeResult OfficePackage::Probe(std::span<const std::byte> bytes) {
  ProbeResult res;
  const auto ole2 = internal::ProbeOle2Container(bytes);
  if (ole2.is_ole2) {
    res.is_ole2_compound = true;
    res.is_encrypted = ole2.is_encrypted_ooxml;
    res.detail = ole2.is_encrypted_ooxml
                     ? "Encrypted OOXML container (OLE2 EncryptedPackage)"
                     : ("Legacy OLE2 binary Office format (" + ole2.legacy_hint + ")");
    return res;
  }
  auto pkg = Open(bytes);
  if (!pkg.Succeeded()) {
    res.detail = pkg.Error().message;
    return res;
  }
  res.is_zip_container = true;
  res.format = pkg.Value().Format();
  res.detail = std::string(FormatName(res.format));
  return res;
}

OfficeResult<ProbeResult> OfficePackage::Probe(const huxerui::File& file) {
  auto pkg = Open(file);
  if (pkg.Succeeded()) {
    ProbeResult res;
    res.is_zip_container = true;
    res.format = pkg.Value().Format();
    res.detail = std::string(FormatName(res.format));
    return OfficeResult<ProbeResult>::Success(std::move(res));
  }
  if (pkg.Error().code == OfficeErrorCode::EncryptedDocument) {
    return OfficeResult<ProbeResult>::Success(
        ProbeResult{DocumentFormat::Unknown, false, true, true, pkg.Error().message});
  }
  if (pkg.Error().code == OfficeErrorCode::LegacyBinaryFormat) {
    return OfficeResult<ProbeResult>::Success(
        ProbeResult{DocumentFormat::Unknown, false, true, false, pkg.Error().message});
  }
  return OfficeResult<ProbeResult>::Failure(std::move(pkg.Error()));
}

OfficeResult<OfficePackage> OfficePackage::Open(const huxerui::File& file, OpenOptions options) {
  // Open via file path directly so huge 500MB+ files don't get copied into RAM!
  auto store = internal::ZipStore::OpenFilePath(file.Path(), options);
  if (!store.Succeeded()) {
    return OfficeResult<OfficePackage>::Failure(std::move(store.Error()));
  }
  auto state = internal::PackageState::Create(std::move(store.Value()), options);
  if (!state.Succeeded()) {
    return OfficeResult<OfficePackage>::Failure(std::move(state.Error()));
  }
  return OfficeResult<OfficePackage>::Success(OfficePackage(std::move(state.Value())));
}

OfficeResult<OfficePackage> OfficePackage::Open(huxerui::Bytes bytes, OpenOptions options) {
  auto store = internal::ZipStore::OpenMemory(std::move(bytes), options);
  if (!store.Succeeded()) {
    return OfficeResult<OfficePackage>::Failure(std::move(store.Error()));
  }
  auto state = internal::PackageState::Create(std::move(store.Value()), options);
  if (!state.Succeeded()) {
    return OfficeResult<OfficePackage>::Failure(std::move(state.Error()));
  }
  return OfficeResult<OfficePackage>::Success(OfficePackage(std::move(state.Value())));
}

OfficeResult<OfficePackage> OfficePackage::Open(std::span<const std::byte> bytes, OpenOptions options) {
  huxerui::Bytes owned(bytes.begin(), bytes.end());
  return Open(std::move(owned), options);
}

huxerui::Task<OfficeResult<OfficePackage>> OfficePackage::OpenAsync(huxerui::File file,
                                                                    OpenOptions options) {
  co_return co_await huxerui::RunWorker([f = std::move(file), opts = options]() {
    return OfficePackage::Open(f, opts);
  });
}

huxerui::Task<OfficeResult<OfficePackage>> OfficePackage::OpenAsync(huxerui::FileReference file,
                                                                    OpenOptions options) {
  auto bytes = co_await file.ReadBytesAsync();
  if (!bytes.Succeeded()) {
    co_return OfficeResult<OfficePackage>::Failure(MapIoError(bytes.Error()));
  }
  co_return co_await huxerui::RunWorker([b = std::move(bytes.Value()), opts = options]() mutable {
    return OfficePackage::Open(std::move(b), opts);
  });
}

DocumentFormat OfficePackage::Format() const noexcept { return state_->Format(); }
const ProducerInfo& OfficePackage::Producer() const noexcept { return state_->Producer(); }
const DocumentMetadata& OfficePackage::Metadata() const noexcept { return state_->Metadata(); }

std::vector<std::string> OfficePackage::PartNames() const {
  std::vector<std::string> out;
  for (const auto& e : state_->Store().Entries()) {
    if (!e.is_directory) out.push_back(e.normalized_name);
  }
  return out;
}

OfficeResult<huxerui::Bytes> OfficePackage::ReadPart(std::string_view part_path) const {
  const auto* entry =
      state_->Store().FindEntry(part_path, state_->Options().wps_compatibility_mode);
  if (!entry) {
    return OfficeResult<huxerui::Bytes>::Failure(
        {OfficeErrorCode::MissingRequiredPart, "Part not found: " + std::string(part_path),
         std::string(part_path), std::nullopt});
  }
  return state_->Store().ReadEntry(*entry, state_->Options().max_part_bytes);
}

OfficeResult<OfficeDocument> OfficePackage::ReadDocument(ParseOptions options) const {
  OfficeDocument doc;
  doc.SetFormat(state_->Format());
  doc.Producer() = state_->Producer();
  doc.Metadata() = state_->Metadata();

  OfficeResult<void> res = OfficeResult<void>::Success();
  switch (state_->Format()) {
    case DocumentFormat::Docx:
      res = internal::ParseDocxPackage(*state_, options, doc);
      break;
    case DocumentFormat::Xlsx:
      res = internal::ParseXlsxPackage(*state_, options, doc);
      break;
    case DocumentFormat::Pptx:
      res = internal::ParsePptxPackage(*state_, options, doc);
      break;
    case DocumentFormat::Unknown:
      return OfficeResult<OfficeDocument>::Failure(
          {OfficeErrorCode::UnsupportedFormat, "Unknown document format", {}, std::nullopt});
  }
  if (!res.Succeeded()) return OfficeResult<OfficeDocument>::Failure(std::move(res.Error()));
  return OfficeResult<OfficeDocument>::Success(std::move(doc));
}

huxerui::Task<OfficeResult<OfficeDocument>> OfficePackage::ReadDocumentAsync(ParseOptions options) const {
  auto st = state_;
  co_return co_await huxerui::RunWorker([st = std::move(st), opts = options]() {
    OfficePackage tmp(st);
    return tmp.ReadDocument(opts);
  });
}

OfficeResult<WordReader> OfficePackage::OpenWordReader() const {
  if (state_->Format() != DocumentFormat::Docx) {
    return OfficeResult<WordReader>::Failure(
        {OfficeErrorCode::UnsupportedFormat, "Package is not a DOCX document", {}, std::nullopt});
  }
  return OfficeResult<WordReader>::Success(WordReader(state_));
}

} // namespace huxerui::office
