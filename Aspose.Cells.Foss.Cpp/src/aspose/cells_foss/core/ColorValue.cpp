#include "aspose/cells_foss/core/ColorValue.h"

#include <functional>

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

ColorValue::ColorValue(std::uint8_t a, std::uint8_t r, std::uint8_t g, std::uint8_t b) noexcept
    : _a(a), _r(r), _g(g), _b(b)
{
}

ColorValue ColorValue::FromTheme(int themeIndex, std::optional<double> tint) noexcept
{
    ColorValue color;
    color._themeIndex = themeIndex;
    color._tint = tint;
    return color;
}

ColorValue ColorValue::FromIndexed(int indexed) noexcept
{
    ColorValue color;
    color._indexed = indexed;
    return color;
}

bool ColorValue::Equals(const ColorValue& other) const noexcept
{
    return _a == other._a
        && _r == other._r
        && _g == other._g
        && _b == other._b
        && _themeIndex == other._themeIndex
        && _tint == other._tint
        && _indexed == other._indexed;
}

int ColorValue::GetHashCode() const noexcept
{
    std::uint32_t hash = _a;
    hash = (hash * 397u) ^ static_cast<std::uint32_t>(_r);
    hash = (hash * 397u) ^ static_cast<std::uint32_t>(_g);
    hash = (hash * 397u) ^ static_cast<std::uint32_t>(_b);
    hash = (hash * 397u) ^ static_cast<std::uint32_t>(_themeIndex.value_or(0));
    hash = (hash * 397u) ^ static_cast<std::uint32_t>(
        _tint.has_value() ? std::hash<double>{}(*_tint) : 0u);
    hash = (hash * 397u) ^ static_cast<std::uint32_t>(_indexed.value_or(0));
    return static_cast<int>(hash);
}

}}}  // namespace Aspose::Cells_FOSS::Core
