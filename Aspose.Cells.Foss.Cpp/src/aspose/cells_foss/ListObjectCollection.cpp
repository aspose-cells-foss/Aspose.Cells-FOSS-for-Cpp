#include "aspose/cells_foss/ListObjectCollection.h"
#include "ListObjectSupport.h"

#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/core/CellAddress.h"
#include "aspose/cells_foss/core/ListObjectModel.h"
#include "aspose/cells_foss/core/WorkbookModel.h"
#include "aspose/cells_foss/core/WorksheetModel.h"

#include <stdexcept>
#include <string>

namespace Aspose {
namespace Cells_FOSS {

ListObjectCollection::ListObjectCollection(
    Core::WorksheetModel& worksheetModel,
    Core::WorkbookModel& workbookModel)
    : _worksheetModel(worksheetModel)
    , _workbookModel(workbookModel)
{
}

int ListObjectCollection::GetCount() const noexcept
{
    return static_cast<int>(_worksheetModel.GetListObjects().size());
}

ListObject ListObjectCollection::operator[](int index) const
{
    const auto& models = _worksheetModel.GetListObjects();
    if (index < 0 || index >= static_cast<int>(models.size())) {
        throw CellsException("Table index " + std::to_string(index) + " is out of range.");
    }
    return ListObject(models[static_cast<std::size_t>(index)], &_worksheetModel, &_workbookModel);
}

ListObject ListObjectCollection::operator[](std::string_view name) const
{
    const auto& models = _worksheetModel.GetListObjects();
    for (const auto& model : models) {
        if (ListObjectSupport::EqualsIgnoreCaseAscii(model->GetDisplayName(), name)) {
            return ListObject(model, &_worksheetModel, &_workbookModel);
        }
    }

    throw CellsException(
        "No table with display name '" + std::string(name) + "' was found.");
}

int ListObjectCollection::Add(
    int startRow, int startColumn, int endRow, int endColumn, bool hasHeaders)
{
    auto& models = _worksheetModel.GetListObjects();
    ListObjectSupport::ValidateRange(startRow, startColumn, endRow, endColumn);
    ListObjectSupport::ValidateNoOverlap(
        models, startRow, startColumn, endRow, endColumn, nullptr);

    const int tableNumber = ListObjectSupport::FindNextAvailableTableNumber(_workbookModel);
    auto model = ListObjectSupport::CreateModel(
        _worksheetModel, startRow, startColumn, endRow, endColumn, hasHeaders, tableNumber);
    models.push_back(std::move(model));
    return static_cast<int>(models.size()) - 1;
}

int ListObjectCollection::Add(
    std::string_view startCellName, std::string_view endCellName, bool hasHeaders)
{
    Core::CellAddress startCell;
    Core::CellAddress endCell;
    try {
        startCell = Core::CellAddress::Parse(startCellName);
    } catch (const std::exception&) {
        throw CellsException(
            "The start cell reference '" + std::string(startCellName) + "' is invalid.");
    }

    try {
        endCell = Core::CellAddress::Parse(endCellName);
    } catch (const std::exception&) {
        throw CellsException(
            "The end cell reference '" + std::string(endCellName) + "' is invalid.");
    }

    return Add(startCell.GetRowIndex(), startCell.GetColumnIndex(),
               endCell.GetRowIndex(), endCell.GetColumnIndex(), hasHeaders);
}

void ListObjectCollection::RemoveAt(int index)
{
    auto& models = _worksheetModel.GetListObjects();
    if (index < 0 || index >= static_cast<int>(models.size())) {
        throw CellsException("Table index " + std::to_string(index) + " is out of range.");
    }
    models.erase(models.begin() + index);
}

void ListObjectCollection::Clear() noexcept
{
    _worksheetModel.GetListObjects().clear();
}

}}  // namespace Aspose::Cells_FOSS
