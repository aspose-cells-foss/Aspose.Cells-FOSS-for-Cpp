#pragma once

#include <memory>
#include <string>
#include <string_view>

#include "aspose/cells_foss/ListColumnCollection.h"
#include "aspose/cells_foss/TableStyleType.h"

namespace Aspose {
namespace Cells_FOSS {

namespace Core {
class ListObjectModel;
class WorkbookModel;
class WorksheetModel;
}  // namespace Core

/// Represents an Excel table (structured reference / ListObject).
class ListObject final {
public:
    ListObject(
        std::shared_ptr<Core::ListObjectModel> model,
        Core::WorksheetModel* worksheetModel,
        Core::WorkbookModel* workbookModel);

    /// Gets or sets the user-visible table name. Must be non-empty, start with
    /// a letter, '_' or '\', contain no whitespace, and be unique across all
    /// tables and defined names in the workbook (case-insensitive).
    /// Throws CellsException on violation.
    std::string GetDisplayName() const;
    void SetDisplayName(std::string_view value);

    /// Gets or sets an optional comment for the table.
    std::string GetComment() const;
    void SetComment(std::string_view value);

    /// Gets the zero-based row index of the first row.
    int GetStartRow() const noexcept;

    /// Gets the zero-based column index of the first column.
    int GetStartColumn() const noexcept;

    /// Gets the zero-based row index of the last row.
    int GetEndRow() const noexcept;

    /// Gets the zero-based column index of the last column.
    int GetEndColumn() const noexcept;

    /// Gets or sets whether the first row of the table range is a header row.
    bool GetShowHeaderRow() const noexcept;
    void SetShowHeaderRow(bool value) noexcept;

    /// Gets or sets whether the last row of the table range is a totals row.
    bool GetShowTotals() const noexcept;
    void SetShowTotals(bool value) noexcept;

    /// Gets or sets the built-in table style type.
    /// Setting Custom preserves the current TableStyleName.
    TableStyleType GetTableStyleType() const noexcept;
    void SetTableStyleType(TableStyleType value);

    /// Gets or sets the raw table style name used in the SpreadsheetML tableStyleInfo element.
    std::string GetTableStyleName() const;
    void SetTableStyleName(std::string_view value);

    /// Gets or sets whether the first column receives special styling.
    bool GetShowTableStyleFirstColumn() const noexcept;
    void SetShowTableStyleFirstColumn(bool value) noexcept;

    /// Gets or sets whether the last column receives special styling.
    bool GetShowTableStyleLastColumn() const noexcept;
    void SetShowTableStyleLastColumn(bool value) noexcept;

    /// Gets or sets whether alternating row stripes are shown.
    bool GetShowTableStyleRowStripes() const noexcept;
    void SetShowTableStyleRowStripes(bool value) noexcept;

    /// Gets or sets whether alternating column stripes are shown.
    bool GetShowTableStyleColumnStripes() const noexcept;
    void SetShowTableStyleColumnStripes(bool value) noexcept;

    /// Gets the collection of columns in this table.
    ListColumnCollection GetListColumns() const noexcept;

    /// Resizes the table to the specified zero-based inclusive range, rebuilding columns.
    /// Throws CellsException if the range is invalid or overlaps another table.
    void Resize(int startRow, int startColumn, int endRow, int endColumn, bool hasHeaders);

    /// Shows the autoFilter drop-down buttons on the table header row.
    void ShowAutoFilter() noexcept;

    /// Hides the autoFilter drop-down buttons from the table header row.
    void RemoveAutoFilter() noexcept;

    /// Removes the table structure, leaving cell data in place. Idempotent.
    void ConvertToRange();

private:
    std::shared_ptr<Core::ListObjectModel> _model;
    Core::WorksheetModel* _worksheetModel;
    Core::WorkbookModel* _workbookModel;
};

}}  // namespace Aspose::Cells_FOSS
