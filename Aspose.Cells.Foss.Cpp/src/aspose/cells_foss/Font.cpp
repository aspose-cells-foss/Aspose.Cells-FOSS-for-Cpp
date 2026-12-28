#include "aspose/cells_foss/Font.h"
#include "aspose/cells_foss/core/InvariantNumber.h"

#include <functional>
#include <string>

namespace Aspose {
namespace Cells_FOSS {

namespace {

const char* UnderlineTypeToString(FontUnderlineType type) noexcept
{
    switch (type) {
    case FontUnderlineType::None:             return "None";
    case FontUnderlineType::Single:           return "Single";
    case FontUnderlineType::Double:           return "Double";
    case FontUnderlineType::Accounting:       return "Accounting";
    case FontUnderlineType::DoubleAccounting: return "DoubleAccounting";
    case FontUnderlineType::Dash:             return "Dash";
    case FontUnderlineType::DashDotDotHeavy:  return "DashDotDotHeavy";
    case FontUnderlineType::DashDotHeavy:     return "DashDotHeavy";
    case FontUnderlineType::DashedHeavy:      return "DashedHeavy";
    case FontUnderlineType::DashLong:         return "DashLong";
    case FontUnderlineType::DashLongHeavy:    return "DashLongHeavy";
    case FontUnderlineType::DotDash:          return "DotDash";
    case FontUnderlineType::DotDotDash:       return "DotDotDash";
    case FontUnderlineType::Dotted:           return "Dotted";
    case FontUnderlineType::DottedHeavy:      return "DottedHeavy";
    case FontUnderlineType::Heavy:            return "Heavy";
    case FontUnderlineType::Wave:             return "Wave";
    case FontUnderlineType::WavyDouble:       return "WavyDouble";
    case FontUnderlineType::WavyHeavy:        return "WavyHeavy";
    case FontUnderlineType::Words:            return "Words";
    default:                                  return "None";
    }
}

}  // namespace

bool Font::Equals(const Font& other) const noexcept
{
    return _name == other._name
        && _size == other._size
        && _bold == other._bold
        && _italic == other._italic
        && _underline == other._underline
        && _strikeThrough == other._strikeThrough
        && _color.Equals(other._color);
}

int Font::GetHashCode() const noexcept
{
    std::uint32_t hash = 17u;
    hash = hash * 31u + static_cast<std::uint32_t>(std::hash<std::string>{}(_name));
    hash = hash * 31u + static_cast<std::uint32_t>(std::hash<double>{}(_size));
    hash = hash * 31u + (_bold ? 1u : 0u);
    hash = hash * 31u + (_italic ? 1u : 0u);
    hash = hash * 31u + static_cast<std::uint32_t>(_underline);
    hash = hash * 31u + (_strikeThrough ? 1u : 0u);
    hash = hash * 31u + static_cast<std::uint32_t>(_color.GetHashCode());
    return static_cast<int>(hash);
}

std::string Font::ToString() const
{
    return "Font(Name=" + _name
        + ", Size=" + Core::InvariantNumber::FormatDoubleRoundTrip(_size)
        + ", Bold=" + (_bold ? "True" : "False")
        + ", Italic=" + (_italic ? "True" : "False")
        + ", Underline=" + UnderlineTypeToString(_underline)
        + ", Strikeout=" + (_strikeThrough ? "True" : "False")
        + ", Argb=" + std::to_string(GetArgbColor()) + ")";
}

Font Font::Clone() const
{
    Font copy;
    copy._name = _name;
    copy._size = _size;
    copy._bold = _bold;
    copy._italic = _italic;
    copy._underline = _underline;
    copy._strikeThrough = _strikeThrough;
    copy._color = _color;
    return copy;
}

}}  // namespace Aspose::Cells_FOSS
