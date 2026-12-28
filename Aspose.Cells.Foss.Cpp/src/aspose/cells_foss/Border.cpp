#include "aspose/cells_foss/Border.h"

#include <cstdint>

namespace Aspose {
namespace Cells_FOSS {

int Border::GetHashCode() const noexcept
{
    std::uint32_t hash = 17u;
    hash = hash * 31u + static_cast<std::uint32_t>(_lineStyle);
    hash = hash * 31u + static_cast<std::uint32_t>(_color.GetHashCode());
    return static_cast<int>(hash);
}

Border Border::Clone() const
{
    Border copy;
    copy._lineStyle = _lineStyle;
    copy._color = _color;
    return copy;
}

}}  // namespace Aspose::Cells_FOSS
