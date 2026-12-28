#pragma once

#include <string>

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

/// <summary>
/// Represents worksheet view model.
/// </summary>
class WorksheetViewModel {
public:
    /// <summary>
    /// Constructs a WorksheetViewModel with default values.
    /// </summary>
    WorksheetViewModel();

    /// <summary>
    /// Gets or sets a value indicating whether show grid lines.
    /// </summary>
    bool GetShowGridLines() const;
    void SetShowGridLines(bool value);

    /// <summary>
    /// Gets or sets a value indicating whether show row column headers.
    /// </summary>
    bool GetShowRowColumnHeaders() const;
    void SetShowRowColumnHeaders(bool value);

    /// <summary>
    /// Gets or sets a value indicating whether show zeros.
    /// </summary>
    bool GetShowZeros() const;
    void SetShowZeros(bool value);

    /// <summary>
    /// Gets or sets a value indicating whether right to left.
    /// </summary>
    bool GetRightToLeft() const;
    void SetRightToLeft(bool value);

    /// <summary>
    /// Gets or sets the zoom scale.
    /// </summary>
    int GetZoomScale() const;
    void SetZoomScale(int value);

    /// <summary>
    /// Gets or sets the sheet view mode such as "normal" or "pageLayout".
    /// </summary>
    const std::string& GetViewType() const noexcept { return m_viewType; }
    void SetViewType(std::string value) { m_viewType = std::move(value); }

    /// <summary>
    /// Gets or sets the top-left visible cell for the worksheet view.
    /// </summary>
    const std::string& GetTopLeftCell() const noexcept { return m_topLeftCell; }
    void SetTopLeftCell(std::string value) { m_topLeftCell = std::move(value); }

    /// <summary>
    /// Gets or sets a value indicating whether the worksheet tab is selected.
    /// </summary>
    bool GetTabSelected() const noexcept { return m_tabSelected; }
    void SetTabSelected(bool value) noexcept { m_tabSelected = value; }

    /// <summary>
    /// Gets or sets the active cell stored in the primary selection.
    /// </summary>
    const std::string& GetSelectionActiveCell() const noexcept { return m_selectionActiveCell; }
    void SetSelectionActiveCell(std::string value) { m_selectionActiveCell = std::move(value); }

    /// <summary>
    /// Alias for GetSelectionActiveCell / SetSelectionActiveCell.
    /// </summary>
    const std::string& GetActiveCell() const noexcept { return m_selectionActiveCell; }
    void SetActiveCell(std::string value) { m_selectionActiveCell = std::move(value); }

    /// <summary>
    /// Gets or sets the sqref stored in the primary selection.
    /// </summary>
    const std::string& GetSelectionSqref() const noexcept { return m_selectionSqref; }
    void SetSelectionSqref(std::string value) { m_selectionSqref = std::move(value); }

private:
    bool m_showGridLines;
    bool m_showRowColumnHeaders;
    bool m_showZeros;
    bool m_rightToLeft;
    int m_zoomScale;
    std::string m_viewType;
    std::string m_topLeftCell;
    bool m_tabSelected;
    std::string m_selectionActiveCell;
    std::string m_selectionSqref;
};

} // namespace Core
} // namespace Cells_FOSS
} // namespace Aspose
