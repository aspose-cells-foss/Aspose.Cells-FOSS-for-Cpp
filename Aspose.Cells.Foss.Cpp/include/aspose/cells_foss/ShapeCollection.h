#pragma once

#include "aspose/cells_foss/AutoShapeType.h"
#include "aspose/cells_foss/Shape.h"

#include <memory>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

namespace Core {
class ShapeModel;
}  // namespace Core

/// Represents the collection of drawing objects (shapes) on a worksheet.
class ShapeCollection final {
public:
    explicit ShapeCollection(std::vector<std::shared_ptr<Core::ShapeModel>>& models);

    /// Gets the number of shapes in the collection.
    int GetCount() const noexcept;

    /// Gets the shape at the specified zero-based index.
    /// Throws CellsException if index is out of range.
    Shape operator[](int index) const;

    /// Adds a new shape to the worksheet and returns its zero-based index.
    /// Throws CellsException if anchor bounds are invalid.
    int Add(int upperLeftRow,
            int upperLeftColumn,
            int lowerRightRow,
            int lowerRightColumn,
            AutoShapeType shapeType);

    /// Removes the shape at the specified zero-based index.
    /// Throws CellsException if index is out of range.
    void RemoveAt(int index);

    /// Removes all shapes from the worksheet.
    void Clear() noexcept;

private:
    std::vector<std::shared_ptr<Core::ShapeModel>>& _models;
};

}}  // namespace Aspose::Cells_FOSS
