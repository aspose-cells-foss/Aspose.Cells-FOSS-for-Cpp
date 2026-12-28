#include "aspose/cells_foss/ListObject.h"
#include "ListObjectSupport.h"

#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/core/ListObjectModel.h"
#include "aspose/cells_foss/core/WorkbookModel.h"
#include "aspose/cells_foss/core/WorksheetModel.h"

#include <algorithm>
#include <string>
#include <utility>

namespace Aspose {
namespace Cells_FOSS {

ListObject::ListObject(
    std::shared_ptr<Core::ListObjectModel> model,
    Core::WorksheetModel* worksheetModel,
    Core::WorkbookModel* workbookModel)
    : _model(std::move(model))
    , _worksheetModel(worksheetModel)
    , _workbookModel(workbookModel)
{
}

std::string ListObject::GetDisplayName() const
{
    return _model->GetDisplayName();
}

void ListObject::SetDisplayName(std::string_view value)
{
    ListObjectSupport::ValidateDisplayName(value);
    ListObjectSupport::ValidateUniqueDisplayName(
        _workbookModel, _worksheetModel, value, _model.get());
    _model->SetDisplayName(std::string(value));
    _model->SetName(std::string(value));
}

std::string ListObject::GetComment() const
{
    return _model->GetComment();
}

void ListObject::SetComment(std::string_view value)
{
    _model->SetComment(std::string(value));
}

int ListObject::GetStartRow() const noexcept
{
    return _model->GetStartRow();
}

int ListObject::GetStartColumn() const noexcept
{
    return _model->GetStartColumn();
}

int ListObject::GetEndRow() const noexcept
{
    return _model->GetEndRow();
}

int ListObject::GetEndColumn() const noexcept
{
    return _model->GetEndColumn();
}

bool ListObject::GetShowHeaderRow() const noexcept
{
    return _model->GetShowHeaderRow();
}

void ListObject::SetShowHeaderRow(bool value) noexcept
{
    _model->SetShowHeaderRow(value);
    _model->SetHasAutoFilter(value);
}

bool ListObject::GetShowTotals() const noexcept
{
    return _model->GetShowTotals();
}

void ListObject::SetShowTotals(bool value) noexcept
{
    if (value == _model->GetShowTotals()) {
        return;
    }

    if (value) {
        if (_model->GetEndRow() < ListObjectSupport::MaxRowCount - 1) {
            _model->SetEndRow(_model->GetEndRow() + 1);
        }
    } else {
        if (_model->GetEndRow() > _model->GetStartRow()) {
            _model->SetEndRow(_model->GetEndRow() - 1);
        }
    }

    _model->SetShowTotals(value);
}

TableStyleType ListObject::GetTableStyleType() const noexcept
{
    return ListObjectSupport::TableStyleTypeFromName(_model->GetTableStyleName());
}

void ListObject::SetTableStyleType(TableStyleType value)
{
    if (value != TableStyleType::Custom) {
        _model->SetTableStyleName(ListObjectSupport::TableStyleTypeToName(value));
    }
}

std::string ListObject::GetTableStyleName() const
{
    return _model->GetTableStyleName();
}

void ListObject::SetTableStyleName(std::string_view value)
{
    _model->SetTableStyleName(std::string(value));
}

bool ListObject::GetShowTableStyleFirstColumn() const noexcept
{
    return _model->GetShowFirstColumn();
}

void ListObject::SetShowTableStyleFirstColumn(bool value) noexcept
{
    _model->SetShowFirstColumn(value);
}

bool ListObject::GetShowTableStyleLastColumn() const noexcept
{
    return _model->GetShowLastColumn();
}

void ListObject::SetShowTableStyleLastColumn(bool value) noexcept
{
    _model->SetShowLastColumn(value);
}

bool ListObject::GetShowTableStyleRowStripes() const noexcept
{
    return _model->GetShowRowStripes();
}

void ListObject::SetShowTableStyleRowStripes(bool value) noexcept
{
    _model->SetShowRowStripes(value);
}

bool ListObject::GetShowTableStyleColumnStripes() const noexcept
{
    return _model->GetShowColumnStripes();
}

void ListObject::SetShowTableStyleColumnStripes(bool value) noexcept
{
    _model->SetShowColumnStripes(value);
}

ListColumnCollection ListObject::GetListColumns() const noexcept
{
    return ListColumnCollection(_model);
}

void ListObject::Resize(int startRow, int startColumn, int endRow, int endColumn, bool hasHeaders)
{
    ListObjectSupport::ValidateRange(startRow, startColumn, endRow, endColumn);
    if (_worksheetModel != nullptr) {
        ListObjectSupport::ValidateNoOverlap(
            _worksheetModel->GetListObjects(),
            startRow, startColumn, endRow, endColumn, _model.get());
    }

    _model->SetStartRow(startRow);
    _model->SetStartColumn(startColumn);
    _model->SetEndRow(endRow);
    _model->SetEndColumn(endColumn);
    _model->SetShowHeaderRow(hasHeaders);
    _model->SetHasAutoFilter(hasHeaders);

    if (_worksheetModel != nullptr) {
        ListObjectSupport::RebuildColumns(*_model, *_worksheetModel);
    }
}

void ListObject::ShowAutoFilter() noexcept
{
    _model->SetHasAutoFilter(true);
}

void ListObject::RemoveAutoFilter() noexcept
{
    _model->SetHasAutoFilter(false);
}

void ListObject::ConvertToRange()
{
    if (_worksheetModel == nullptr) {
        return;
    }

    auto& tables = _worksheetModel->GetListObjects();
    tables.erase(
        std::remove_if(tables.begin(), tables.end(),
                       [this](const std::shared_ptr<Core::ListObjectModel>& item) {
                           return item.get() == _model.get();
                       }),
        tables.end());
}

}}  // namespace Aspose::Cells_FOSS
