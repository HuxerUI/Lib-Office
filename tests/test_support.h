#pragma once

#include <catch2/catch_test_macros.hpp>
#include <huxerui/office.h>

#include <cmath>
#include <iostream>

namespace office_test {

inline bool Near(double a, double b, double eps = 0.01) {
  return std::isfinite(a) && std::isfinite(b) && std::fabs(a - b) <= eps;
}

} // namespace office_test

#define EXPECT(...) CHECK(static_cast<bool>(__VA_ARGS__))
