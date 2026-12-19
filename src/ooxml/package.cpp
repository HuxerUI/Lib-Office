#include <huxerui/office/package.h>

#include "ooxml/format_parsers.h"
#include "ooxml/ooxml_crypto.h"
#include "ooxml/opc.h"
#include "ooxml/zip.h"

namespace huxerui::office {

namespace {

OfficeError MapIoError(const IoError& err) {
  OfficeErrorCode code = OfficeErrorCode::IoError;
  if (err.code == IoErrorCode::NotFound) code = OfficeErrorCode::FileNotFound;
  else if (err.code == IoErrorCode::TooLarge) code = OfficeErrorCode::LimitExceeded;
  return OfficeError{code, err.message, {}, err};
}

} // namespace

WordReader::WordReader(std::shared_ptr<internal::PackageImpl> impl) : impl_(std::move(impl)) {}
WordReader::WordReader(WordReader&&) noexcept = default;
WordReader& WordReader::operator=(WordReader&&) noexcept = default;
WordReader::~WordReader() = default;

OfficeResult<void> WordReader::StreamBlocks(std::function<bool(const DocumentBlock&)> on_block) const {
  return internal::StreamDocxBlocks(*impl_, std::move(on_block));
}

OfficePackage::OfficePackage(std::shared_ptr<internal::PackageImpl> impl)
    : impl_(std::move(impl)) {}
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
  res.format = pkg->Format();
  res.detail = std::string(FormatName(res.format));
  return res;
}

OfficeResult<ProbeResult> OfficePackage::Probe(const File& file) {
  auto pkg = Open(file);
  if (pkg.Succeeded()) {
    ProbeResult res;
    res.is_zip_container = true;
    res.format = pkg->Format();
    res.detail = std::string(FormatName(res.format));
    return OfficeResult<ProbeResult>::Success(std::move(res));
  }
  if (pkg.Error().code == OfficeErrorCode::EncryptedDocument) {
    bool is_ole2 = false;
    if (auto stream = file.OpenRead(); stream.Succeeded()) {
      Bytes hdr(16);
      if (auto n = stream->Read(hdr); n.Succeeded() && n.Value() >= 8) {
        hdr.resize(n.Value());
        is_ole2 = internal::ProbeOle2Container(hdr).is_ole2;
      }
    }
    return OfficeResult<ProbeResult>::Success(
        ProbeResult{DocumentFormat::Unknown, !is_ole2, is_ole2, true, pkg.Error().message});
  }
  if (pkg.Error().code == OfficeErrorCode::LegacyBinaryFormat) {
    return OfficeResult<ProbeResult>::Success(
        ProbeResult{DocumentFormat::Unknown, false, true, false, pkg.Error().message});
  }
  return OfficeResult<ProbeResult>::Failure(std::move(pkg.Error()));
}

OfficeResult<OfficePackage> OfficePackage::Open(const File& file, OpenOptions options) {
  // Open via file path directly so huge 500MB+ files don't get copied into RAM!
  auto store = internal::ZipStore::OpenFilePath(file.Path(), options);
  if (!store.Succeeded()) {
    if ((store.Error().code == OfficeErrorCode::EncryptedDocument ||
         store.Error().code == OfficeErrorCode::LegacyBinaryFormat) && !options.password.empty()) {
      auto raw = file.ReadBytes();
      if (!raw.Succeeded()) {
        return OfficeResult<OfficePackage>::Failure(MapIoError(raw.Error()));
      }
      if (internal::ProbeOle2Container(raw.Value()).is_encrypted_ooxml) {
        auto decrypted = internal::DecryptOoxmlPackage(raw.Value(), options.password);
        if (!decrypted.Succeeded()) {
          return OfficeResult<OfficePackage>::Failure(std::move(decrypted.Error()));
        }
        return Open(std::move(decrypted.Value()), options);
      }
    }
    return OfficeResult<OfficePackage>::Failure(std::move(store.Error()));
  }
  auto impl = internal::PackageImpl::Create(std::move(store.Value()), options);
  if (!impl.Succeeded()) {
    return OfficeResult<OfficePackage>::Failure(std::move(impl.Error()));
  }
  return OfficeResult<OfficePackage>::Success(OfficePackage(std::move(impl.Value())));
}

OfficeResult<OfficePackage> OfficePackage::Open(Bytes bytes, OpenOptions options) {
  if (!options.password.empty() && internal::ProbeOle2Container(bytes).is_encrypted_ooxml) {
    auto decrypted = internal::DecryptOoxmlPackage(bytes, options.password);
    if (!decrypted.Succeeded()) {
      return OfficeResult<OfficePackage>::Failure(std::move(decrypted.Error()));
    }
    bytes = std::move(decrypted.Value());
  }
  auto store = internal::ZipStore::OpenMemory(std::move(bytes), options);
  if (!store.Succeeded()) {
    return OfficeResult<OfficePackage>::Failure(std::move(store.Error()));
  }
  auto impl = internal::PackageImpl::Create(std::move(store.Value()), options);
  if (!impl.Succeeded()) {
    return OfficeResult<OfficePackage>::Failure(std::move(impl.Error()));
  }
  return OfficeResult<OfficePackage>::Success(OfficePackage(std::move(impl.Value())));
}

OfficeResult<OfficePackage> OfficePackage::Open(std::span<const std::byte> bytes, OpenOptions options) {
  Bytes owned(bytes.begin(), bytes.end());
  return Open(std::move(owned), options);
}

Task<OfficeResult<OfficePackage>> OfficePackage::OpenAsync(File file,
                                                                    OpenOptions options) {
  co_return co_await RunWorker([f = std::move(file), opts = options]() {
    return OfficePackage::Open(f, opts);
  });
}

Task<OfficeResult<OfficePackage>> OfficePackage::OpenAsync(FileReference file,
                                                                    OpenOptions options) {
  auto bytes = co_await file.ReadBytesAsync();
  if (!bytes.Succeeded()) {
    co_return OfficeResult<OfficePackage>::Failure(MapIoError(bytes.Error()));
  }
  co_return co_await RunWorker([b = std::move(bytes.Value()), opts = options]() mutable {
    return OfficePackage::Open(std::move(b), opts);
  });
}

DocumentFormat OfficePackage::Format() const noexcept { return impl_->Format(); }

const ProducerInfo& OfficePackage::Producer() const noexcept { return impl_->Producer(); }

const DocumentMetadata& OfficePackage::Metadata() const noexcept { return impl_->Metadata(); }

std::vector<std::string> OfficePackage::PartNames() const {
  std::vector<std::string> out;
  for (const auto& e : impl_->Store().Entries()) {
    if (!e.is_directory) out.push_back(e.normalized_name);
  }
  return out;
}

OfficeResult<Bytes> OfficePackage::ReadPart(std::string_view part_path) const {
  const auto* entry =
      impl_->Store().FindEntry(part_path, impl_->Options().wps_compatibility_mode);
  if (!entry) {
    return OfficeResult<Bytes>::Failure(
        {OfficeErrorCode::MissingRequiredPart, "Part not found: " + std::string(part_path),
         std::string(part_path), std::nullopt});
  }
  return impl_->Store().ReadEntry(*entry, impl_->Options().max_part_bytes);
}

OfficeResult<OfficeDocument> OfficePackage::ReadDocument(ParseOptions options) const {
  OfficeDocument doc;
  doc.Producer() = impl_->Producer();
  doc.Metadata() = impl_->Metadata();

  bool truncated = false;
  OfficeResult<void> res = OfficeResult<void>::Success();
  switch (impl_->Format()) {
    case DocumentFormat::Docx:
      doc.content_.emplace<WordDocument>();
      res = internal::ParseDocxPackage(*impl_, options, doc, truncated);
      break;
    case DocumentFormat::Xlsx:
      doc.content_.emplace<Workbook>();
      res = internal::ParseXlsxPackage(*impl_, options, doc, truncated);
      break;
    case DocumentFormat::Pptx:
      doc.content_.emplace<Presentation>();
      res = internal::ParsePptxPackage(*impl_, options, doc);
      break;
    case DocumentFormat::Unknown:
      return OfficeResult<OfficeDocument>::Failure(
          {OfficeErrorCode::UnsupportedFormat, "Unknown document format", {}, std::nullopt});
  }
  if (!res.Succeeded()) return OfficeResult<OfficeDocument>::Failure(std::move(res.Error()));
  doc.media_source_ = truncated ? impl_->TruncatedSource() : impl_;
  return OfficeResult<OfficeDocument>::Success(std::move(doc));
}

Task<OfficeResult<OfficeDocument>> OfficePackage::ReadDocumentAsync(ParseOptions options) const {
  auto st = impl_;
  co_return co_await RunWorker([st = std::move(st), opts = options]() {
    OfficePackage tmp(st);
    return tmp.ReadDocument(opts);
  });
}

OfficeResult<WordReader> OfficePackage::OpenWordReader() const {
  if (impl_->Format() != DocumentFormat::Docx) {
    return OfficeResult<WordReader>::Failure(
        {OfficeErrorCode::UnsupportedFormat, "Package is not a DOCX document", {}, std::nullopt});
  }
  return OfficeResult<WordReader>::Success(WordReader(impl_));
}

} // namespace huxerui::office
