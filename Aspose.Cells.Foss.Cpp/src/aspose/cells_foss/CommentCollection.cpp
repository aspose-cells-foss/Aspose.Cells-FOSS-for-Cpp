#include "aspose/cells_foss/CommentCollection.h"

#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/core/CellAddress.h"
#include "aspose/cells_foss/core/CommentModel.h"

#include <stdexcept>
#include <string>

namespace Aspose {
namespace Cells_FOSS {

namespace {

constexpr int kMaxExcelRows = 1048576;
constexpr int kMaxExcelColumns = 16384;

bool TryParseCell(std::string_view cellName, Core::CellAddress& address) noexcept
{
    try {
        address = Core::CellAddress::Parse(cellName);
        return true;
    } catch (...) {
        return false;
    }
}

}  // namespace

CommentCollection::CommentCollection(std::vector<std::shared_ptr<Core::CommentModel>>& models)
    : _models(models)
{
}

int CommentCollection::GetCount() const noexcept
{
    return static_cast<int>(_models.size());
}

Comment CommentCollection::operator[](int index) const
{
    if (index < 0 || index >= static_cast<int>(_models.size())) {
        throw CellsException("Comment index " + std::to_string(index) + " is out of range.");
    }
    return Comment(_models[static_cast<std::size_t>(index)]);
}

std::optional<Comment> CommentCollection::operator[](std::string_view cellName) const
{
    Core::CellAddress address;
    if (!TryParseCell(cellName, address)) {
        return std::nullopt;
    }

    for (const auto& model : _models) {
        if (model->GetRow() == address.GetRowIndex() &&
            model->GetColumn() == address.GetColumnIndex()) {
            return Comment(model);
        }
    }

    return std::nullopt;
}

Comment CommentCollection::Add(int row, int column)
{
    if (row < 0 || row >= kMaxExcelRows) {
        throw CellsException("Comment row is out of valid Excel bounds.");
    }
    if (column < 0 || column >= kMaxExcelColumns) {
        throw CellsException("Comment column is out of valid Excel bounds.");
    }

    for (const auto& existing : _models) {
        if (existing->GetRow() == row && existing->GetColumn() == column) {
            throw CellsException(
                "A comment already exists at row " + std::to_string(row) +
                ", column " + std::to_string(column) + ".");
        }
    }

    auto model = std::make_shared<Core::CommentModel>();
    model->SetRow(row);
    model->SetColumn(column);
    _models.push_back(model);
    return Comment(std::move(model));
}

Comment CommentCollection::Add(std::string_view cellName)
{
    Core::CellAddress address;
    if (!TryParseCell(cellName, address)) {
        throw CellsException(
            "'" + std::string(cellName) + "' is not a valid A1-style cell reference.");
    }
    return Add(address.GetRowIndex(), address.GetColumnIndex());
}

void CommentCollection::RemoveAt(int index)
{
    if (index < 0 || index >= static_cast<int>(_models.size())) {
        throw CellsException("Comment index " + std::to_string(index) + " is out of range.");
    }
    _models.erase(_models.begin() + index);
}

void CommentCollection::RemoveAt(std::string_view cellName)
{
    Core::CellAddress address;
    if (!TryParseCell(cellName, address)) {
        return;
    }

    for (std::size_t i = 0; i < _models.size(); ++i) {
        if (_models[i]->GetRow() == address.GetRowIndex() &&
            _models[i]->GetColumn() == address.GetColumnIndex()) {
            _models.erase(_models.begin() + static_cast<std::ptrdiff_t>(i));
            return;
        }
    }
}

void CommentCollection::Clear() noexcept
{
    _models.clear();
}

}}  // namespace Aspose::Cells_FOSS
