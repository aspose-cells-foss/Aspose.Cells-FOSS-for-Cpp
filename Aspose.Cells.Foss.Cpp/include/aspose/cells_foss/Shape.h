#pragma once

#include "aspose/cells_foss/AutoShapeType.h"

#include <memory>
#include <string>
#include <string_view>

namespace Aspose {
namespace Cells_FOSS {

namespace Core {
class ShapeModel;
}  // namespace Core

/// Represents a drawing object (auto shape) anchored to a worksheet.
class Shape final {
public:
    explicit Shape(std::shared_ptr<Core::ShapeModel> model);

    /// Gets or sets the display name of the shape.
    std::string GetName() const;
    void SetName(std::string_view value);

    /// Gets or sets the zero-based row index of the upper-left anchor cell.
    /// Throws CellsException if value is negative.
    int GetUpperLeftRow() const noexcept;
    void SetUpperLeftRow(int value);

    /// Gets or sets the zero-based column index of the upper-left anchor cell.
    /// Throws CellsException if value is negative.
    int GetUpperLeftColumn() const noexcept;
    void SetUpperLeftColumn(int value);

    /// Gets or sets the zero-based row index of the lower-right anchor cell.
    int GetLowerRightRow() const noexcept;
    void SetLowerRightRow(int value);

    /// Gets or sets the zero-based column index of the lower-right anchor cell.
    int GetLowerRightColumn() const noexcept;
    void SetLowerRightColumn(int value);

    /// Gets or sets the DrawingML preset geometry type (e.g. "rect", "rightArrow").
    /// An empty value defaults to "rect".
    std::string GetGeometryType() const;
    void SetGeometryType(std::string_view value);

    /// Gets or sets the preset auto shape type. Setting this updates GeometryType.
    AutoShapeType GetAutoShapeType() const noexcept;
    void SetAutoShapeType(AutoShapeType value);

private:
    std::shared_ptr<Core::ShapeModel> _model;
};

}}  // namespace Aspose::Cells_FOSS
