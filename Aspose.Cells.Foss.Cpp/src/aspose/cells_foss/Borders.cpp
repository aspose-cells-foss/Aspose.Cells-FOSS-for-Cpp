#include "aspose/cells_foss/Borders.h"

#include <cstdint>

namespace Aspose {
namespace Cells_FOSS {

bool Borders::Equals(const Borders& other) const noexcept
{
    return _left.Equals(other._left)
        && _right.Equals(other._right)
        && _top.Equals(other._top)
        && _bottom.Equals(other._bottom)
        && _diagonal.Equals(other._diagonal)
        && _diagonalUp == other._diagonalUp
        && _diagonalDown == other._diagonalDown;
}

int Borders::GetHashCode() const noexcept
{
    std::uint32_t hash = 17u;
    hash = hash * 31u + static_cast<std::uint32_t>(_left.GetHashCode());
    hash = hash * 31u + static_cast<std::uint32_t>(_right.GetHashCode());
    hash = hash * 31u + static_cast<std::uint32_t>(_top.GetHashCode());
    hash = hash * 31u + static_cast<std::uint32_t>(_bottom.GetHashCode());
    hash = hash * 31u + static_cast<std::uint32_t>(_diagonal.GetHashCode());
    hash = hash * 31u + (_diagonalUp ? 1u : 0u);
    hash = hash * 31u + (_diagonalDown ? 1u : 0u);
    return static_cast<int>(hash);
}

Borders Borders::Clone() const
{
    Borders copy;
    copy._left = _left.Clone();
    copy._right = _right.Clone();
    copy._top = _top.Clone();
    copy._bottom = _bottom.Clone();
    copy._diagonal = _diagonal.Clone();
    copy._diagonalUp = _diagonalUp;
    copy._diagonalDown = _diagonalDown;
    return copy;
}

}}  // namespace Aspose::Cells_FOSS
