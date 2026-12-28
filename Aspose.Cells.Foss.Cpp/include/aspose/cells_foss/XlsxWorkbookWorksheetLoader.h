#pragma once

#include "aspose/cells_foss/LoadDiagnostics.h"
#include "aspose/cells_foss/LoadOptions.h"
#include "aspose/cells_foss/StylesheetLoadContext.h"
#include "aspose/cells_foss/WorksheetDefinedNamesState.h"
#include "aspose/cells_foss/XmlDocument.h"
#include "aspose/cells_foss/core/DateSystem.h"
#include "aspose/cells_foss/core/WorksheetModel.h"

#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

class ZipArchive;

/// Provides static methods for loading worksheet XML parts in the XLSX workbook
/// serializer.
class XlsxWorkbookWorksheetLoader {
public:
    XlsxWorkbookWorksheetLoader() = delete;

    /// Loads a worksheet model from its parsed XML document and associated
    /// workbook state.
    static Core::WorksheetModel LoadWorksheet(
        std::string_view sheetName,
        const XmlDocument& worksheetDocument,
        const std::unordered_map<std::string, std::string>& worksheetHyperlinkTargets,
        Core::DateSystem dateSystem,
        const std::vector<std::string>& sharedStrings,
        StylesheetLoadContext& stylesheet,
        LoadDiagnostics& diagnostics,
        const LoadOptions& options,
        const WorksheetDefinedNamesState& definedNamesState,
        const ZipArchive* archive = nullptr,
        std::string_view worksheetUri = {});
};

}}  // namespace Aspose::Cells_FOSS
