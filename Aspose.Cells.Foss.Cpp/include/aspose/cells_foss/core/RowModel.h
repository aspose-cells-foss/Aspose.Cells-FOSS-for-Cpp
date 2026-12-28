#pragma once
#include <optional>
#include <utility>

#include "aspose/cells_foss/core/StyleValue.h"

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

/// <summary>
/// Represents row model.
/// </summary>
class RowModel final {
public:
    /// <summary>
    /// Initializes a new instance of the RowModel class.
    /// </summary>
    RowModel();

    /// <summary>
    /// Gets or sets the height.
    /// </summary>
    std::optional<double> GetHeight() const noexcept { return _height; }
    void SetHeight(std::optional<double> value) noexcept { _height = value; }

    /// <summary>
    /// Gets or sets a value indicating whether hidden.
    /// </summary>
    bool GetHidden() const noexcept { return _hidden; }
    void SetHidden(bool value) noexcept { _hidden = value; }

    /// <summary>
    /// Gets or sets the style index.
    /// </summary>
    std::optional<int> GetStyleIndex() const noexcept { return _styleIndex; }
    void SetStyleIndex(std::optional<int> value) noexcept { _styleIndex = value; }

    /// <summary>
    /// Gets or sets the resolved style value for the row metadata.
    /// </summary>
    const std::optional<StyleValue>& GetStyle() const noexcept { return _style; }
    void SetStyle(std::optional<StyleValue> value) { _style = std::move(value); }

private:
    std::optional<double> _height;
    bool _hidden = false;
    std::optional<int> _styleIndex;
    std::optional<StyleValue> _style;
};

}}}  // namespace Aspose::Cells_FOSS::Core
