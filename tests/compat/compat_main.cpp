#include "compat_support.h"

#include <chrono>
#include <iostream>

int main() {
  const auto t0 = std::chrono::steady_clock::now();
  std::cout << "=== HuxerUI::Office Compatibility & Stress Corpus Suite ===\n";

  office_compat::RunDocxCompatCorpus();
  office_compat::RunXlsxCompatCorpus();
  office_compat::RunPptxCompatCorpus();
  office_compat::RunAdversarialFuzzCorpus();
  office_compat::RunLayoutMicroTeXAndConcurrencyCorpus();
  office_compat::RunGoldenFixturesCorpus();

  const auto ms = std::chrono::duration_cast<std::chrono::milliseconds>(
      std::chrono::steady_clock::now() - t0).count();

  if (office_compat::g_failures == 0) {
    std::cout << "ALL COMPAT CORPUS TESTS PASSED! (" << office_compat::g_checks
              << " checks in " << ms << " ms)\n";
    return 0;
  }
  std::cerr << "COMPAT CORPUS TESTS FAILED: " << office_compat::g_failures
            << " failure(s) out of " << office_compat::g_checks << " checks (" << ms << " ms).\n";
  return 1;
}
