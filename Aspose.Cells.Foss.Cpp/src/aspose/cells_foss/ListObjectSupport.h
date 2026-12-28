#pragma once

#include <memory>
#include <string>
#include <string_view>
#include <vector>

#include "aspose/cells_foss/TableStyleType.h"

namespace Aspose {
namespace Cells_FOSS {

namespace Core {
class ListObjectModel;
class WorkbookModel;
class WorksheetModel;
}  // namespace Core

/// Internal helpers for ListObject validation, naming, and model construction.
class ListObjectSupport final {
public:
    ListObjectSupport() = delete;

    static constexpr int MaxRowCount = 1048576;
    static constexpr int MaxColumnCount = 16384;

    static void ValidateRange(int startRow, int startColumn, int endRow, int endColumn);

    static void ValidateDisplayName(std::string_view displayName);

    static bool EqualsIgnoreCaseAscii(std::string_view left, std::string_view right) noexcept;

    static bool IsNameUsedInWorkbook(
        const Core::WorkbookModel* workbookModel,
        const Core::WorksheetModel* fallbackWorksheet,
        std::string_view candidate,
        const Core::ListObjectModel* skipModel) noexcept;

    static void ValidateUniqueDisplayName(
        const Core::WorkbookModel* workbookModel,
        const Core::WorksheetModel* fallbackWorksheet,
        std::string_view displayName,
        const Core::ListObjectModel* skipModel);

    static int FindNextAvailableTableNumber(const Core::WorkbookModel& workbookModel);

    static void ValidateNoOverlap(
        const std::vector<std::shared_ptr<Core::ListObjectModel>>& existing,
        int startRow,
        int startColumn,
        int endRow,
        int endColumn,
        const Core::ListObjectModel* skipModel);

    static bool RangesOverlap(
        int r1s, int c1s, int r1e, int c1e,
        int r2s, int c2s, int r2e, int c2e) noexcept;

    static std::shared_ptr<Core::ListObjectModel> CreateModel(
        const Core::WorksheetModel& worksheetModel,
        int startRow,
        int startColumn,
        int endRow,
        int endColumn,
        bool hasHeaders,
        int tableNumber);

    static void RebuildColumns(
        Core::ListObjectModel& model,
        const Core::WorksheetModel& worksheetModel);

    static std::string TableStyleTypeToName(TableStyleType type);

    static TableStyleType TableStyleTypeFromName(std::string_view name) noexcept;
};

}}  // namespace Aspose::Cells_FOSS
