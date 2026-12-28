#pragma once

#include "aspose/cells_foss/LoadDiagnostics.h"
#include "aspose/cells_foss/LoadOptions.h"
#include "aspose/cells_foss/ZipArchive.h"
#include "aspose/cells_foss/core/WorksheetModel.h"

#include <string_view>

namespace Aspose {
namespace Cells_FOSS {

/// Internal XLSX loader for legacy worksheet comments (xl/commentsN.xml and xl/drawings/vmlDrawingN.vml).
class XlsxWorkbookCommentsLoader final {
public:
    XlsxWorkbookCommentsLoader() = delete;

    /// Loads comments and VML shape metadata associated with the worksheet.
    static void LoadComments(
        Core::WorksheetModel& worksheetModel,
        const ZipArchive& archive,
        std::string_view worksheetUri,
        LoadDiagnostics& diagnostics,
        const LoadOptions& options,
        std::string_view sheetName);
};

}}  // namespace Aspose::Cells_FOSS
