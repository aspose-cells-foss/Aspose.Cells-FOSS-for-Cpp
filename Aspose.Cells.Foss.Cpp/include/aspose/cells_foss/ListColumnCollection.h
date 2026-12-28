#pragma once

#include <memory>

#include "aspose/cells_foss/ListColumn.h"

namespace Aspose {
namespace Cells_FOSS {

namespace Core {
class ListObjectModel;
}  // namespace Core

/// Represents the ordered collection of columns in an Excel table.
class ListColumnCollection final {
public:
    explicit ListColumnCollection(std::shared_ptr<Core::ListObjectModel> model);

    /// Gets the number of columns in the table.
    int GetCount() const noexcept;

    /// Gets the column at the specified zero-based index.
    /// Throws CellsException if index is out of range.
    ListColumn operator[](int index) const;

private:
    std::shared_ptr<Core::ListObjectModel> _model;
};

}}  // namespace Aspose::Cells_FOSS
