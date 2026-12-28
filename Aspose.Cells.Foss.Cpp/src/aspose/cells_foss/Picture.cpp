#include "aspose/cells_foss/Picture.h"
#include "XlsxWorkbookPictures.h"

#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/core/PictureModel.h"

#include <utility>

namespace Aspose {
namespace Cells_FOSS {

Picture::Picture(std::shared_ptr<Core::PictureModel> model)
    : _model(std::move(model))
{
}

std::string Picture::GetName() const
{
    return _model->GetName();
}

void Picture::SetName(std::string_view value)
{
    _model->SetName(std::string(value));
}

int Picture::GetUpperLeftRow() const noexcept
{
    return _model->GetUpperLeftRow();
}

void Picture::SetUpperLeftRow(int value)
{
    if (value < 0) {
        throw CellsException("UpperLeftRow must be non-negative.");
    }
    _model->SetUpperLeftRow(value);
}

int Picture::GetUpperLeftColumn() const noexcept
{
    return _model->GetUpperLeftColumn();
}

void Picture::SetUpperLeftColumn(int value)
{
    if (value < 0) {
        throw CellsException("UpperLeftColumn must be non-negative.");
    }
    _model->SetUpperLeftColumn(value);
}

int Picture::GetLowerRightRow() const noexcept
{
    return _model->GetLowerRightRow();
}

void Picture::SetLowerRightRow(int value)
{
    _model->SetLowerRightRow(value);
}

int Picture::GetLowerRightColumn() const noexcept
{
    return _model->GetLowerRightColumn();
}

void Picture::SetLowerRightColumn(int value)
{
    _model->SetLowerRightColumn(value);
}

ImageType Picture::GetImageType() const noexcept
{
    return XlsxWorkbookPictures::ImageTypeFromExtension(_model->GetImageExtension());
}

const std::vector<std::uint8_t>& Picture::GetData() const noexcept
{
    return _model->GetImageData();
}

void Picture::SetData(std::vector<std::uint8_t> value)
{
    if (value.empty()) {
        throw CellsException("Picture data must be non-empty.");
    }
    std::string ext = XlsxWorkbookPictures::DetectImageExtension(value);
    _model->SetImageData(std::move(value));
    _model->SetImageExtension(std::move(ext));
}

}}  // namespace Aspose::Cells_FOSS
