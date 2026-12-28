#pragma once

#include "aspose/cells_foss/LoadDiagnostics.h"
#include "aspose/cells_foss/LoadOptions.h"
#include "aspose/cells_foss/XmlDocument.h"
#include "aspose/cells_foss/XmlElement.h"
#include "aspose/cells_foss/ZipArchive.h"
#include "aspose/cells_foss/core/ListObjectModel.h"
#include "aspose/cells_foss/core/WorksheetModel.h"

#include <string>
#include <string_view>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

/// Internal XLSX serializer and loader for Excel tables (xl/tables/tableN.xml).
class XlsxWorkbookTables final {
public:
    XlsxWorkbookTables() = delete;

    static inline const std::string TableRelationshipType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";

    static inline const std::string TableContentType =
        "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";

    /// Builds xl/tables/tableN.xml for a single ListObjectModel.
    static XmlDocument BuildTableDocument(const Core::ListObjectModel& model, int tableId);

    /// Builds the <tableParts> element for a worksheet using pre-planned rIds from SavePlan.
    static XmlElement BuildTablePartsElement(const std::vector<std::string>& tableRelIds);

    /// Returns sorted persisted worksheet cells augmented with synthesized table header and
    /// totals-row cells for blank slots, without mutating WorksheetModel in memory.
    static std::vector<std::pair<Core::CellAddress, Core::CellRecord>> CollectEffectiveCells(
        const Core::WorksheetModel& worksheet,
        const Core::StyleValue& workbookDefaultStyle);

    /// Loads tables referenced by <tableParts> on the worksheet.
    static void LoadTables(
        Core::WorksheetModel& worksheetModel,
        const XmlElement& worksheetRoot,
        const ZipArchive& archive,
        std::string_view worksheetUri,
        LoadDiagnostics& diagnostics,
        const LoadOptions& options,
        std::string_view sheetName);
};

}}  // namespace Aspose::Cells_FOSS
