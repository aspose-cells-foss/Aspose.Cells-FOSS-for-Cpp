#pragma once

#include <string_view>

#include "aspose/cells_foss/ListObject.h"

namespace Aspose {
namespace Cells_FOSS {

namespace Core {
class WorkbookModel;
class WorksheetModel;
}  // namespace Core

/// Represents the collection of Excel tables on a worksheet.
class ListObjectCollection final {
public:
    ListObjectCollection(
        Core::WorksheetModel& worksheetModel,
        Core::WorkbookModel& workbookModel);

    /// Gets the number of tables on the worksheet.
    int GetCount() const noexcept;

    /// Gets the table at the specified zero-based index.
    /// Throws CellsException if index is out of range.
    ListObject operator[](int index) const;

    /// Gets the table with the specified display name (case-insensitive).
    /// Throws CellsException if no matching table exists.
    ListObject operator[](std::string_view name) const;

    /// Adds a new table covering the specified zero-based inclusive range and returns its index.
    /// Throws CellsException if the range is invalid or overlaps an existing table.
    int Add(int startRow, int startColumn, int endRow, int endColumn, bool hasHeaders);

    /// Adds a new table covering the specified A1-notation cell range and returns its index.
    /// Throws CellsException if either cell reference is invalid or the range is invalid/overlaps.
    int Add(std::string_view startCellName, std::string_view endCellName, bool hasHeaders);

    /// Removes the table at the specified zero-based index, leaving cell data in place.
    /// Throws CellsException if index is out of range.
    void RemoveAt(int index);

    /// Removes all tables from the worksheet, leaving cell data in place.
    void Clear() noexcept;

private:
    Core::WorksheetModel& _worksheetModel;
    Core::WorkbookModel& _workbookModel;
};

}}  // namespace Aspose::Cells_FOSS
