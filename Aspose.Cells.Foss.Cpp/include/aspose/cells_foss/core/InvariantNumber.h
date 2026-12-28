#pragma once

#include <cstdint>
#include <string>
#include <string_view>

namespace Aspose {
namespace Cells_FOSS {
namespace Core {
namespace InvariantNumber {

/// Parses a finite double using the classic "C" locale, trimming ASCII whitespace.
/// Rejects trailing junk, NaN, and Infinity.
bool TryParseDouble(std::string_view text, double& outValue) noexcept;

/// Parses a base-10 32-bit signed integer using the classic "C" locale,
/// trimming ASCII whitespace and rejecting trailing junk or overflow.
bool TryParseInt(std::string_view text, int& outValue) noexcept;

/// Parses a base-10 64-bit signed integer using the classic "C" locale,
/// trimming ASCII whitespace and rejecting trailing junk or overflow.
bool TryParseInt64(std::string_view text, std::int64_t& outValue) noexcept;

/// Formats a double with full round-trip precision in the classic "C" locale
/// (decimal point '.', uppercase 'E' for exponents, "-0" normalized to "0").
std::string FormatDoubleRoundTrip(double value);

/// Formats a double in fixed-point notation in the classic "C" locale, rounded
/// to maxFractionDigits (clamped to [0, 15]), with trailing fractional zeros
/// and any trailing decimal point stripped, and "-0" normalized to "0".
/// Never emits scientific notation for finite values.
std::string FormatDoubleFixedTrimmed(double value, int maxFractionDigits);

}}}}  // namespace Aspose::Cells_FOSS::Core::InvariantNumber
