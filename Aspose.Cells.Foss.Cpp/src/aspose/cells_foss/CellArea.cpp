#include "aspose/cells_foss/CellArea.h"
#include "aspose/cells_foss/core/CellAddress.h"

#include <algorithm>
#include <stdexcept>
#include <string>

namespace Aspose {
namespace Cells_FOSS {

CellArea::CellArea(int firstRow, int firstColumn, int totalRows, int totalColumns)
{
    if (firstRow < 0)
        throw std::out_of_range("firstRow");
    if (firstColumn < 0)
        throw std::out_of_range("firstColumn");
    if (totalRows <= 0)
        throw std::out_of_range("totalRows");
    if (totalColumns <= 0)
        throw std::out_of_range("totalColumns");

    _startRow = firstRow;
    _startColumn = firstColumn;
    _endRow = firstRow + totalRows - 1;
    _endColumn = firstColumn + totalColumns - 1;
}

int CellArea::CompareTo(const CellArea& other) const noexcept
{
    if (_startRow != other._startRow) {
        return _startRow < other._startRow ? -1 : 1;
    }
    if (_startColumn != other._startColumn) {
        return _startColumn < other._startColumn ? -1 : 1;
    }
    if (_endRow != other._endRow) {
        return _endRow < other._endRow ? -1 : 1;
    }
    if (_endColumn != other._endColumn) {
        return _endColumn < other._endColumn ? -1 : 1;
    }
    return 0;
}

std::string CellArea::ToString() const
{
    return "R" + std::to_string(_startRow)
        + "C" + std::to_string(_startColumn)
        + ":R" + std::to_string(_endRow)
        + "C" + std::to_string(_endColumn);
}

CellArea CellArea::CreateCellArea(int startRow, int startColumn, int endRow, int endColumn)
{
    if (startRow < 0)
        throw std::out_of_range("startRow");
    if (startColumn < 0)
        throw std::out_of_range("startColumn");
    if (endRow < startRow)
        throw std::out_of_range("endRow");
    if (endColumn < startColumn)
        throw std::out_of_range("endColumn");

    CellArea area;
    area._startRow = startRow;
    area._startColumn = startColumn;
    area._endRow = endRow;
    area._endColumn = endColumn;
    return area;
}

CellArea CellArea::CreateCellArea(std::string_view startCellName, std::string_view endCellName)
{
    Core::CellAddress start = Core::CellAddress::Parse(startCellName);
    Core::CellAddress end = Core::CellAddress::Parse(endCellName);

    return CreateCellArea(
        (std::min)(start.GetRowIndex(), end.GetRowIndex()),
        (std::min)(start.GetColumnIndex(), end.GetColumnIndex()),
        (std::max)(start.GetRowIndex(), end.GetRowIndex()),
        (std::max)(start.GetColumnIndex(), end.GetColumnIndex()));
}

}}  // namespace Aspose::Cells_FOSS
