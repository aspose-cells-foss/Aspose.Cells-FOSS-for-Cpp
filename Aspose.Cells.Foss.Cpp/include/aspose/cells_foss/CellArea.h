#pragma once

#include <stdexcept>
#include <string>
#include <string_view>

namespace Aspose {
namespace Cells_FOSS {

/// <summary>
/// Represents cell area.
/// </summary>
class CellArea {
public:
    /// <summary>
    /// Initializes a new instance of the <see cref="CellArea"/> class.
    /// Default-constructed area has TotalRows == 0 and TotalColumns == 0.
    /// </summary>
    CellArea() noexcept = default;

    /// <summary>
    /// Initializes a new instance of the <see cref="CellArea"/> class.
    /// </summary>
    /// <param name="firstRow">The zero-based first row index.</param>
    /// <param name="firstColumn">The zero-based first column index.</param>
    /// <param name="totalRows">The total number of rows.</param>
    /// <param name="totalColumns">The total number of columns.</param>
    CellArea(int firstRow, int firstColumn, int totalRows, int totalColumns);

    /// <summary>
    /// Gets or sets the start row of this area.
    /// </summary>
    int GetStartRow() const noexcept { return _startRow; }
    void SetStartRow(int value) noexcept { _startRow = value; }

    /// <summary>
    /// Gets or sets the end row of this area.
    /// </summary>
    int GetEndRow() const noexcept { return _endRow; }
    void SetEndRow(int value) noexcept { _endRow = value; }

    /// <summary>
    /// Gets or sets the start column of this area.
    /// </summary>
    int GetStartColumn() const noexcept { return _startColumn; }
    void SetStartColumn(int value) noexcept { _startColumn = value; }

    /// <summary>
    /// Gets or sets the end column of this area.
    /// </summary>
    int GetEndColumn() const noexcept { return _endColumn; }
    void SetEndColumn(int value) noexcept { _endColumn = value; }

    /// <summary>
    /// Gets the first row.
    /// </summary>
    int GetFirstRow() const noexcept { return _startRow; }

    /// <summary>
    /// Gets the first column.
    /// </summary>
    int GetFirstColumn() const noexcept { return _startColumn; }

    /// <summary>
    /// Gets the total rows.
    /// </summary>
    int GetTotalRows() const noexcept { return _endRow - _startRow + 1; }

    /// <summary>
    /// Gets the total columns.
    /// </summary>
    int GetTotalColumns() const noexcept { return _endColumn - _startColumn + 1; }

    /// <summary>
    /// Compares this CellArea to another by StartRow, StartColumn, EndRow, EndColumn.
    /// </summary>
    int CompareTo(const CellArea& other) const noexcept;

    /// <summary>
    /// Returns a string representation ("R{StartRow}C{StartColumn}:R{EndRow}C{EndColumn}").
    /// </summary>
    std::string ToString() const;

    /// <summary>
    /// Creates the cell area.
    /// </summary>
    static CellArea CreateCellArea(int startRow, int startColumn, int endRow, int endColumn);

    /// <summary>
    /// Creates the cell area.
    /// </summary>
    static CellArea CreateCellArea(std::string_view startCellName, std::string_view endCellName);

    friend bool operator==(const CellArea& lhs, const CellArea& rhs) noexcept
    {
        return lhs._startRow == rhs._startRow
            && lhs._startColumn == rhs._startColumn
            && lhs._endRow == rhs._endRow
            && lhs._endColumn == rhs._endColumn;
    }

    friend bool operator!=(const CellArea& lhs, const CellArea& rhs) noexcept
    {
        return !(lhs == rhs);
    }

    friend bool operator<(const CellArea& lhs, const CellArea& rhs) noexcept
    {
        return lhs.CompareTo(rhs) < 0;
    }

private:
    int _startRow = 0;
    int _startColumn = 0;
    int _endRow = -1;
    int _endColumn = -1;
};

}}  // namespace Aspose::Cells_FOSS
