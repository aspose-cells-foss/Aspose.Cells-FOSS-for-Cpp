#pragma once

#include "aspose/cells_foss/LoadDiagnostics.h"
#include "aspose/cells_foss/LoadOptions.h"
#include "aspose/cells_foss/XmlElement.h"
#include "aspose/cells_foss/ZipArchive.h"
#include "aspose/cells_foss/core/WorksheetModel.h"

#include <string_view>

namespace Aspose {
namespace Cells_FOSS {

/// Internal loader for worksheet drawings (pictures, shapes, connectors, groups, charts, ChartEx).
class XlsxWorkbookPicturesLoader {
public:
    XlsxWorkbookPicturesLoader() = delete;

    static void LoadPictures(
        Core::WorksheetModel& worksheetModel,
        const XmlElement& worksheetRoot,
        const ZipArchive& archive,
        std::string_view worksheetUri,
        LoadDiagnostics& diagnostics,
        const LoadOptions& options,
        std::string_view sheetName);
};

}}  // namespace Aspose::Cells_FOSS
