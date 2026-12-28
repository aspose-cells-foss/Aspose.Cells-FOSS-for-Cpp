#include "aspose/cells_foss/core/InvariantNumber.h"

#include <algorithm>
#include <charconv>
#include <cmath>
#include <limits>
#include <string>
#include <string_view>

namespace Aspose {
namespace Cells_FOSS {
namespace Core {
namespace InvariantNumber {

namespace {

bool IsAsciiSpace(char ch) noexcept
{
    return ch == ' ' || ch == '\t' || ch == '\n' ||
           ch == '\r' || ch == '\v' || ch == '\f';
}

std::string_view TrimAsciiWhitespace(std::string_view text) noexcept
{
    while (!text.empty() && IsAsciiSpace(text.front())) {
        text.remove_prefix(1);
    }
    while (!text.empty() && IsAsciiSpace(text.back())) {
        text.remove_suffix(1);
    }
    return text;
}

bool IsAsciiDigit(char ch) noexcept
{
    return ch >= '0' && ch <= '9';
}

}  // anonymous namespace

bool TryParseInt64(std::string_view text, std::int64_t& outValue) noexcept
{
    std::string_view trimmed = TrimAsciiWhitespace(text);
    if (trimmed.empty()) {
        return false;
    }

    if (trimmed.front() == '+') {
        trimmed.remove_prefix(1);
        if (trimmed.empty() || !IsAsciiDigit(trimmed.front())) {
            return false;
        }
    }

    std::int64_t parsed = 0;
    const char* begin = trimmed.data();
    const char* end = begin + trimmed.size();
    const auto result = std::from_chars(begin, end, parsed, 10);
    if (result.ec != std::errc() || result.ptr != end) {
        return false;
    }

    outValue = parsed;
    return true;
}

bool TryParseInt(std::string_view text, int& outValue) noexcept
{
    std::int64_t parsed = 0;
    if (!TryParseInt64(text, parsed)) {
        return false;
    }
    if (parsed < static_cast<std::int64_t>(std::numeric_limits<int>::min()) ||
        parsed > static_cast<std::int64_t>(std::numeric_limits<int>::max())) {
        return false;
    }

    outValue = static_cast<int>(parsed);
    return true;
}

bool TryParseDouble(std::string_view text, double& outValue) noexcept
{
    std::string_view trimmed = TrimAsciiWhitespace(text);
    if (trimmed.empty()) {
        return false;
    }

    if (trimmed.front() == '+') {
        trimmed.remove_prefix(1);
        if (trimmed.empty()) {
            return false;
        }
        if (trimmed.front() == '+' || trimmed.front() == '-') {
            return false;
        }
    }

    // Reject NaN, Inf, Infinity, and hex floats by requiring a decimal prefix.
    std::size_t firstNumIdx = 0;
    if (trimmed[0] == '-') {
        firstNumIdx = 1;
        if (firstNumIdx >= trimmed.size()) {
            return false;
        }
    }
    const char lead = trimmed[firstNumIdx];
    if (!IsAsciiDigit(lead) && lead != '.') {
        return false;
    }
    if (lead == '.' && (firstNumIdx + 1 >= trimmed.size() ||
                        !IsAsciiDigit(trimmed[firstNumIdx + 1]))) {
        return false;
    }

    double parsed = 0.0;
    const char* begin = trimmed.data();
    const char* end = begin + trimmed.size();
    const auto result = std::from_chars(begin, end, parsed, std::chars_format::general);
    if (result.ec != std::errc() || result.ptr != end) {
        return false;
    }
    if (!std::isfinite(parsed)) {
        return false;
    }

    outValue = parsed;
    return true;
}

std::string FormatDoubleRoundTrip(double value)
{
    if (std::isnan(value)) {
        return "NaN";
    }
    if (std::isinf(value)) {
        return value < 0.0 ? "-Infinity" : "Infinity";
    }
    if (value == 0.0) {
        return "0";
    }

    char buf[64];
    const auto result = std::to_chars(buf, buf + sizeof(buf), value);
    if (result.ec != std::errc()) {
        return "0";
    }

    std::string out(buf, result.ptr);
    for (char& ch : out) {
        if (ch == 'e') {
            ch = 'E';
        }
    }
    return out;
}

std::string FormatDoubleFixedTrimmed(double value, int maxFractionDigits)
{
    if (std::isnan(value)) {
        return "NaN";
    }
    if (std::isinf(value)) {
        return value < 0.0 ? "-Infinity" : "Infinity";
    }

    const int digits = (std::max)(0, (std::min)(15, maxFractionDigits));
    if (value == 0.0) {
        return "0";
    }

    // Fixed-point double output fits comfortably in 512 bytes (max ~326 chars).
    char buf[512];
    const auto result = std::to_chars(buf, buf + sizeof(buf), value,
                                      std::chars_format::fixed, digits);
    if (result.ec != std::errc()) {
        return FormatDoubleRoundTrip(value);
    }

    std::string out(buf, result.ptr);
    const auto dotPos = out.find('.');
    if (dotPos != std::string::npos) {
        const auto lastNonZero = out.find_last_not_of('0');
        if (lastNonZero == dotPos) {
            out.erase(dotPos);
        } else if (lastNonZero != std::string::npos) {
            out.erase(lastNonZero + 1);
        }
    }

    if (out == "-0") {
        return "0";
    }
    return out;
}

}}}}  // namespace Aspose::Cells_FOSS::Core::InvariantNumber
