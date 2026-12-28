#include "aspose/cells_foss/ShapeCollection.h"
#include "XlsxWorkbookPictures.h"

#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/core/ShapeModel.h"

#include <string>
#include <utility>

namespace Aspose {
namespace Cells_FOSS {

ShapeCollection::ShapeCollection(std::vector<std::shared_ptr<Core::ShapeModel>>& models)
    : _models(models)
{
}

int ShapeCollection::GetCount() const noexcept
{
    return static_cast<int>(_models.size());
}

Shape ShapeCollection::operator[](int index) const
{
    if (index < 0 || index >= static_cast<int>(_models.size())) {
        throw CellsException("Shape index " + std::to_string(index) + " is out of range.");
    }
    return Shape(_models[static_cast<std::size_t>(index)]);
}

int ShapeCollection::Add(
    int upperLeftRow,
    int upperLeftColumn,
    int lowerRightRow,
    int lowerRightColumn,
    AutoShapeType shapeType)
{
    if (upperLeftRow < 0) {
        throw CellsException("upperLeftRow must be non-negative.");
    }
    if (upperLeftColumn < 0) {
        throw CellsException("upperLeftColumn must be non-negative.");
    }
    if (lowerRightRow < upperLeftRow) {
        throw CellsException("lowerRightRow must be >= upperLeftRow.");
    }
    if (lowerRightColumn < upperLeftColumn) {
        throw CellsException("lowerRightColumn must be >= upperLeftColumn.");
    }

    const int index = static_cast<int>(_models.size());
    auto model = std::make_shared<Core::ShapeModel>();
    model->SetName("Shape " + std::to_string(index + 1));
    model->SetUpperLeftRow(upperLeftRow);
    model->SetUpperLeftColumn(upperLeftColumn);
    model->SetLowerRightRow(lowerRightRow);
    model->SetLowerRightColumn(lowerRightColumn);
    model->SetGeometryType(XlsxWorkbookPictures::AutoShapeTypeToGeometry(shapeType));
    _models.push_back(std::move(model));
    return index;
}

void ShapeCollection::RemoveAt(int index)
{
    if (index < 0 || index >= static_cast<int>(_models.size())) {
        throw CellsException("Shape index " + std::to_string(index) + " is out of range.");
    }
    _models.erase(_models.begin() + index);
}

void ShapeCollection::Clear() noexcept
{
    _models.clear();
}

}}  // namespace Aspose::Cells_FOSS
