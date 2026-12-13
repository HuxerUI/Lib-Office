#pragma once

#include <huxerui/office.h>

#include <cmath>
#include <iostream>

namespace office_test {

inline int g_failures = 0;

inline void Check(bool cond, const char* expr, const char* file, int line) {
  if (!cond) {
    std::cerr << "[FAIL] " << file << ":" << line << ": " << expr << "\n";
    ++g_failures;
  }
}

inline bool Near(double a, double b, double eps = 0.01) {
  return std::fabs(a - b) <= eps;
}

void RunExportTests();

void RunSearchTests();

void RunWordFeatureTests();

void RunSpreadsheetFeatureTests();

void RunPresentationFeatureTests();

void RunShellFeatureTests();

} // namespace office_test

#define EXPECT(expr) ::office_test::Check(static_cast<bool>(expr), #expr, __FILE__, __LINE__)
