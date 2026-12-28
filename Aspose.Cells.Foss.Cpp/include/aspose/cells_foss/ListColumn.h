#pragma once

#include <memory>
#include <string>
#include <string_view>

#include "aspose/cells_foss/TotalsCalculation.h"

namespace Aspose {
namespace Cells_FOSS {

namespace Core {
class ListColumnModel;
}  // namespace Core

/// Represents a single column in an Excel table.
class ListColumn final {
public:
    explicit ListColumn(std::shared_ptr<Core::ListColumnModel> model);

    /// Gets or sets the column header name displayed in the header row.
    /// Throws CellsException if value is empty.
    std::string GetName() const;
    void SetName(std::string_view value);

    /// Gets or sets the aggregation function shown in the totals row cell.
    TotalsCalculation GetTotalsCalculation() const noexcept;
    void SetTotalsCalculation(TotalsCalculation value);

    /// Gets or sets the static label shown in the totals row when TotalsCalculation is None.
    std::string GetTotalsRowLabel() const;
    void SetTotalsRowLabel(std::string_view value);

    /// Gets or sets the custom formula used when TotalsCalculation is Custom.
    std::string GetTotalsRowFormula() const;
    void SetTotalsRowFormula(std::string_view value);

private:
    std::shared_ptr<Core::ListColumnModel> _model;
};

}}  // namespace Aspose::Cells_FOSS
