#include "aspose/cells_foss/Comment.h"

#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/core/CommentModel.h"

#include <string>
#include <utility>

namespace Aspose {
namespace Cells_FOSS {

Comment::Comment(std::shared_ptr<Core::CommentModel> model)
    : _model(std::move(model))
{
}

int Comment::GetRow() const noexcept
{
    return _model->GetRow();
}

int Comment::GetColumn() const noexcept
{
    return _model->GetColumn();
}

std::string Comment::GetAuthor() const
{
    return _model->GetAuthor();
}

void Comment::SetAuthor(std::string_view value)
{
    _model->SetAuthor(std::string(value));
}

std::string Comment::GetNote() const
{
    return _model->GetNote();
}

void Comment::SetNote(std::string_view value)
{
    _model->SetNote(std::string(value));
}

bool Comment::GetIsVisible() const noexcept
{
    return _model->GetIsVisible();
}

void Comment::SetIsVisible(bool value) noexcept
{
    _model->SetIsVisible(value);
}

int Comment::GetWidth() const noexcept
{
    return _model->GetWidth();
}

void Comment::SetWidth(int value)
{
    if (value < 1) {
        throw CellsException("Comment Width must be at least 1 pixel.");
    }
    _model->SetWidth(value);
}

int Comment::GetHeight() const noexcept
{
    return _model->GetHeight();
}

void Comment::SetHeight(int value)
{
    if (value < 1) {
        throw CellsException("Comment Height must be at least 1 pixel.");
    }
    _model->SetHeight(value);
}

}}  // namespace Aspose::Cells_FOSS
