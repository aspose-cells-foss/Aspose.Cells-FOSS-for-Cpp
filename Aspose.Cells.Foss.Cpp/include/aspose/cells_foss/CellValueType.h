#pragma once

namespace Aspose {
namespace Cells_FOSS {

/// Specifies cell value type.
enum class CellValueType
{
    IsUnknown = 0,
    IsNull = 1,
    IsNumeric = 2,
    IsDateTime = 4,
    IsString = 8,
    IsBool = 16,
    IsError = 32,
    Formula = IsUnknown,
    Blank = IsNull,
    Number = IsNumeric,
    DateTime = IsDateTime,
    String = IsString,
    Boolean = IsBool,
};

}}  // namespace Aspose::Cells_FOSS
