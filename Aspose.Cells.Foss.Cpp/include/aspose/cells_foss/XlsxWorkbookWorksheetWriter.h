#pragma once

#include "aspose/cells_foss/XmlDocument.h"
#include "aspose/cells_foss/XmlElement.h"
#include "aspose/cells_foss/core/CellAddress.h"
#include "aspose/cells_foss/core/CellRecord.h"
#include "aspose/cells_foss/core/ColumnRangeModel.h"
#include "aspose/cells_foss/core/DateSystem.h"
#include "aspose/cells_foss/core/MergeRegion.h"
#include "aspose/cells_foss/core/RowModel.h"

#include <string>
#include <unordered_map>
#include <utility>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

class SaveOptions;
class StylesheetSaveContext;
struct WorksheetSavePlan;

namespace Core {
class SharedStringRepository;
class StyleValue;
class WorksheetModel;
}  // namespace Core

/// Provides static methods for building worksheet XML documents and elements
/// in the XLSX workbook serializer.
class XlsxWorkbookWorksheetWriter {
public:
    XlsxWorkbookWorksheetWriter() = delete;

    /// Builds an xl/worksheets/sheetN.xml document.
    static XmlDocument BuildWorksheet(
        Core::WorksheetModel& worksheet,
        const Core::StyleValue& workbookDefaultStyle,
        Core::DateSystem dateSystem,
        Core::SharedStringRepository& sharedStrings,
        const SaveOptions& options,
        StylesheetSaveContext& stylesheet,
        const WorksheetSavePlan* worksheetPlan = nullptr);

    /// Builds a row element with its child cells.
    static XmlElement BuildRowElement(
        int rowIndex,
        const Core::RowModel& rowModel,
        const std::vector<std::pair<Core::CellAddress, Core::CellRecord>>& rowCells,
        Core::DateSystem dateSystem,
        Core::SharedStringRepository& sharedStrings,
        const SaveOptions& options,
        StylesheetSaveContext& stylesheet);

    /// Builds a col element for a column range.
    static XmlElement BuildColumnElement(const Core::ColumnRangeModel& column);

    /// Builds a col element for a column range, resolving style index through StylesheetSaveContext.
    static XmlElement BuildColumnElement(
        const Core::ColumnRangeModel& column,
        const StylesheetSaveContext& stylesheet);

    /// Builds a cell element (c element).
    static XmlElement BuildCell(
        const Core::CellAddress& address,
        const Core::CellRecord& record,
        Core::DateSystem dateSystem,
        Core::SharedStringRepository& sharedStrings,
        const SaveOptions& options,
        StylesheetSaveContext& stylesheet);

    /// Returns true if the row model has any non-default metadata.
    static bool HasRowMetadata(const Core::RowModel& rowModel);

    /// Returns true if the column range has any non-default metadata.
    static bool HasColumnMetadata(const Core::ColumnRangeModel& column);

    /// Collects and sorts the union of row indexes from persisted cells and
    /// row metadata.
    static std::vector<int> GetWorksheetRowIndexes(
        const std::vector<std::pair<Core::CellAddress, Core::CellRecord>>& persistedCells,
        const std::unordered_map<int, Core::RowModel>& rows);

    /// Filters, sorts, and merges adjacent column ranges that share the same
    /// metadata.
    static std::vector<Core::ColumnRangeModel> NormalizeColumnRanges(
        const std::vector<Core::ColumnRangeModel>& columns);

    /// Returns true if two column ranges have identical metadata.
    static bool ColumnMetadataEqual(const Core::ColumnRangeModel& left,
                                    const Core::ColumnRangeModel& right);

    /// Calculates the dimension reference string for the sheetData dimension
    /// element.
    static std::string CalculateDimensionReference(
        const std::vector<std::pair<Core::CellAddress, Core::CellRecord>>& persistedCells,
        const std::vector<Core::MergeRegion>& mergeRegions);
};

}}  // namespace Aspose::Cells_FOSS
