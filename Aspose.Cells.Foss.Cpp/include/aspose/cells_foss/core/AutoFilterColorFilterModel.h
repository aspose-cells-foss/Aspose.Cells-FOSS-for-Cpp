#pragma once
#include <optional>
#include <utility>

#include "aspose/cells_foss/core/StyleValue.h"

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

/// <summary>
/// Represents auto filter color filter model.
/// </summary>
class AutoFilterColorFilterModel {
public:
    AutoFilterColorFilterModel() noexcept = default;

    /// <summary>
    /// Gets or sets a value indicating whether enabled.
    /// </summary>
    bool GetEnabled() const noexcept { return _enabled; }
    void SetEnabled(bool value) noexcept { _enabled = value; }

    /// <summary>
    /// Gets or sets the differential style id.
    /// </summary>
    std::optional<int> GetDifferentialStyleId() const noexcept { return _differentialStyleId; }
    void SetDifferentialStyleId(std::optional<int> value) noexcept { _differentialStyleId = value; }

    /// <summary>
    /// Gets or sets the resolved differential style value for round-trip preservation.
    /// </summary>
    const std::optional<StyleValue>& GetDifferentialStyle() const noexcept { return _differentialStyle; }
    void SetDifferentialStyle(std::optional<StyleValue> value) { _differentialStyle = std::move(value); }

    /// <summary>
    /// Gets or sets a value indicating whether cell color.
    /// </summary>
    bool GetCellColor() const noexcept { return _cellColor; }
    void SetCellColor(bool value) noexcept { _cellColor = value; }

    /// <summary>
    /// Clears the current state.
    /// </summary>
    void Clear() noexcept;

private:
    bool _enabled = false;
    std::optional<int> _differentialStyleId;
    std::optional<StyleValue> _differentialStyle;
    bool _cellColor = false;
};

}}}  // namespace Aspose::Cells_FOSS::Core
