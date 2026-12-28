#include "aspose/cells_foss/ListColumnCollection.h"

#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/core/ListObjectModel.h"

#include <string>
#include <utility>

namespace Aspose {
namespace Cells_FOSS {

ListColumnCollection::ListColumnCollection(std::shared_ptr<Core::ListObjectModel> model)
    : _model(std::move(model))
{
}

int ListColumnCollection::GetCount() const noexcept
{
    return static_cast<int>(_model->GetColumns().size());
}

ListColumn ListColumnCollection::operator[](int index) const
{
    const auto& columns = _model->GetColumns();
    if (index < 0 || index >= static_cast<int>(columns.size())) {
        throw CellsException("Column index " + std::to_string(index) + " is out of range.");
    }
    return ListColumn(columns[static_cast<std::size_t>(index)]);
}

}}  // namespace Aspose::Cells_FOSS
