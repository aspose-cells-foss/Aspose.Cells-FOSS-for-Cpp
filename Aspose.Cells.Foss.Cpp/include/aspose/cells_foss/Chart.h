#pragma once

#include "aspose/cells_foss/ChartType.h"

#include <cstdint>
#include <memory>
#include <string>

namespace Aspose {
namespace Cells_FOSS {

namespace Core {
class ChartModel;
}  // namespace Core

/// Represents a chart embedded in a worksheet.
class Chart final {
public:
    explicit Chart(std::shared_ptr<Core::ChartModel> model);

    /// Gets the chart display name.
    std::string GetName() const;

    /// Gets the chart type.
    ChartType GetChartType() const noexcept;

    /// Gets the zero-based upper-left row of the chart anchor.
    int GetUpperLeftRow() const noexcept;

    /// Gets the zero-based upper-left column of the chart anchor.
    int GetUpperLeftColumn() const noexcept;

    /// Gets the zero-based lower-right row of the chart anchor.
    int GetLowerRightRow() const noexcept;

    /// Gets the zero-based lower-right column of the chart anchor.
    int GetLowerRightColumn() const noexcept;

    /// Gets the width extent in EMU.
    std::int64_t GetExtentCx() const noexcept;

    /// Gets the height extent in EMU.
    std::int64_t GetExtentCy() const noexcept;

private:
    std::shared_ptr<Core::ChartModel> _model;
};

}}  // namespace Aspose::Cells_FOSS
