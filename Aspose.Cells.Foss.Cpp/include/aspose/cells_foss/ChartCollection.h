#pragma once

#include "aspose/cells_foss/Chart.h"
#include "aspose/cells_foss/ChartType.h"

#include <memory>
#include <string_view>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

namespace Core {
class ChartModel;
}  // namespace Core

/// Represents the collection of charts on a worksheet.
class ChartCollection final {
public:
    explicit ChartCollection(std::vector<std::shared_ptr<Core::ChartModel>>& models);

    /// Gets the number of charts on the worksheet.
    int GetCount() const noexcept;

    /// Gets the chart at the specified zero-based index.
    /// Throws CellsException if index is out of range.
    Chart operator[](int index) const;

    /// Adds a new chart of the specified type to the worksheet and returns its zero-based index.
    /// Throws UnsupportedFeatureException for modern ChartEx types or Unknown.
    /// Throws CellsException if anchor bounds are invalid or dataRange is empty.
    int Add(ChartType type,
            std::string_view dataRange,
            int upperLeftRow,
            int upperLeftColumn,
            int lowerRightRow,
            int lowerRightColumn);

    /// Removes the chart at the specified zero-based index.
    /// Throws CellsException if index is out of range.
    void RemoveAt(int index);

    /// Removes all charts from the worksheet.
    void Clear() noexcept;

private:
    std::vector<std::shared_ptr<Core::ChartModel>>& _models;
};

}}  // namespace Aspose::Cells_FOSS
