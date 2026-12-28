#pragma once

#include <memory>
#include <string>
#include <utility>
#include <vector>

#include "aspose/cells_foss/core/ListColumnModel.h"

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

/// Represents the internal model for an Excel table (ListObject).
/// StartRow/StartColumn/EndRow/EndColumn are zero-based inclusive bounds
/// covering the full table range including header and totals rows.
class ListObjectModel final {
public:
    ListObjectModel() = default;

    const std::string& GetDisplayName() const noexcept { return _displayName; }
    void SetDisplayName(std::string value) { _displayName = std::move(value); }

    const std::string& GetName() const noexcept { return _name; }
    void SetName(std::string value) { _name = std::move(value); }

    const std::string& GetComment() const noexcept { return _comment; }
    void SetComment(std::string value) { _comment = std::move(value); }

    int GetStartRow() const noexcept { return _startRow; }
    void SetStartRow(int value) noexcept { _startRow = value; }

    int GetStartColumn() const noexcept { return _startColumn; }
    void SetStartColumn(int value) noexcept { _startColumn = value; }

    int GetEndRow() const noexcept { return _endRow; }
    void SetEndRow(int value) noexcept { _endRow = value; }

    int GetEndColumn() const noexcept { return _endColumn; }
    void SetEndColumn(int value) noexcept { _endColumn = value; }

    bool GetShowHeaderRow() const noexcept { return _showHeaderRow; }
    void SetShowHeaderRow(bool value) noexcept { _showHeaderRow = value; }

    bool GetShowTotals() const noexcept { return _showTotals; }
    void SetShowTotals(bool value) noexcept { _showTotals = value; }

    bool GetHasAutoFilter() const noexcept { return _hasAutoFilter; }
    void SetHasAutoFilter(bool value) noexcept { _hasAutoFilter = value; }

    const std::string& GetTableStyleName() const noexcept { return _tableStyleName; }
    void SetTableStyleName(std::string value) { _tableStyleName = std::move(value); }

    bool GetShowFirstColumn() const noexcept { return _showFirstColumn; }
    void SetShowFirstColumn(bool value) noexcept { _showFirstColumn = value; }

    bool GetShowLastColumn() const noexcept { return _showLastColumn; }
    void SetShowLastColumn(bool value) noexcept { _showLastColumn = value; }

    bool GetShowRowStripes() const noexcept { return _showRowStripes; }
    void SetShowRowStripes(bool value) noexcept { _showRowStripes = value; }

    bool GetShowColumnStripes() const noexcept { return _showColumnStripes; }
    void SetShowColumnStripes(bool value) noexcept { _showColumnStripes = value; }

    const std::vector<std::shared_ptr<ListColumnModel>>& GetColumns() const noexcept { return _columns; }
    std::vector<std::shared_ptr<ListColumnModel>>& GetColumns() noexcept { return _columns; }

private:
    std::string _displayName;
    std::string _name;
    std::string _comment;
    int _startRow = 0;
    int _startColumn = 0;
    int _endRow = 0;
    int _endColumn = 0;
    bool _showHeaderRow = true;
    bool _showTotals = false;
    bool _hasAutoFilter = false;
    std::string _tableStyleName;
    bool _showFirstColumn = false;
    bool _showLastColumn = false;
    bool _showRowStripes = true;
    bool _showColumnStripes = false;
    std::vector<std::shared_ptr<ListColumnModel>> _columns;
};

}}}  // namespace Aspose::Cells_FOSS::Core
