#include "aspose/cells_foss/PictureCollection.h"
#include "XlsxWorkbookPictures.h"

#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/core/PictureModel.h"

#include <cctype>
#include <filesystem>
#include <fstream>
#include <istream>
#include <iterator>
#include <string>
#include <utility>

namespace Aspose {
namespace Cells_FOSS {

namespace {

void ValidateAnchor(int upperLeftRow, int upperLeftColumn, int lowerRightRow, int lowerRightColumn)
{
    if (upperLeftRow < 0) {
        throw CellsException("UpperLeftRow must be non-negative.");
    }
    if (upperLeftColumn < 0) {
        throw CellsException("UpperLeftColumn must be non-negative.");
    }
    if (lowerRightRow < upperLeftRow) {
        throw CellsException("LowerRightRow must be greater than or equal to UpperLeftRow.");
    }
    if (lowerRightColumn < upperLeftColumn) {
        throw CellsException("LowerRightColumn must be greater than or equal to UpperLeftColumn.");
    }
}

std::string AsciiToLower(std::string_view input)
{
    std::string out;
    out.reserve(input.size());
    for (char ch : input) {
        out.push_back(static_cast<char>(std::tolower(static_cast<unsigned char>(ch))));
    }
    return out;
}

}  // namespace

PictureCollection::PictureCollection(std::vector<std::shared_ptr<Core::PictureModel>>& models)
    : _models(models)
{
}

int PictureCollection::GetCount() const noexcept
{
    return static_cast<int>(_models.size());
}

Picture PictureCollection::operator[](int index) const
{
    if (index < 0 || index >= static_cast<int>(_models.size())) {
        throw CellsException("Picture index " + std::to_string(index) + " is out of range.");
    }
    return Picture(_models[static_cast<std::size_t>(index)]);
}

int PictureCollection::Add(
    int upperLeftRow,
    int upperLeftColumn,
    int lowerRightRow,
    int lowerRightColumn,
    std::vector<std::uint8_t> imageData)
{
    ValidateAnchor(upperLeftRow, upperLeftColumn, lowerRightRow, lowerRightColumn);
    if (imageData.empty()) {
        throw CellsException("Image data must be non-empty.");
    }

    const int pictureNumber = static_cast<int>(_models.size()) + 1;
    auto model = std::make_shared<Core::PictureModel>();
    model->SetName("Picture " + std::to_string(pictureNumber));
    model->SetUpperLeftRow(upperLeftRow);
    model->SetUpperLeftColumn(upperLeftColumn);
    model->SetLowerRightRow(lowerRightRow);
    model->SetLowerRightColumn(lowerRightColumn);
    model->SetImageExtension(XlsxWorkbookPictures::DetectImageExtension(imageData));
    model->SetImageData(std::move(imageData));
    _models.push_back(std::move(model));
    return static_cast<int>(_models.size()) - 1;
}

int PictureCollection::Add(
    int upperLeftRow,
    int upperLeftColumn,
    int lowerRightRow,
    int lowerRightColumn,
    std::istream& stream)
{
    ValidateAnchor(upperLeftRow, upperLeftColumn, lowerRightRow, lowerRightColumn);
    if (stream.bad() || (stream.fail() && !stream.eof())) {
        throw CellsException("Image stream is in a failed state.");
    }

    std::vector<std::uint8_t> data;
    char buffer[8192];
    while (stream.read(buffer, sizeof(buffer)) || stream.gcount() > 0) {
        const auto count = static_cast<std::size_t>(stream.gcount());
        data.insert(data.end(),
                    reinterpret_cast<const std::uint8_t*>(buffer),
                    reinterpret_cast<const std::uint8_t*>(buffer) + count);
    }

    if (stream.bad()) {
        throw CellsException("Failed while reading image stream.");
    }
    if (data.empty()) {
        throw CellsException("Image stream is empty.");
    }

    return Add(upperLeftRow, upperLeftColumn, lowerRightRow, lowerRightColumn, std::move(data));
}

int PictureCollection::Add(
    int upperLeftRow,
    int upperLeftColumn,
    int lowerRightRow,
    int lowerRightColumn,
    std::string_view fileName)
{
    ValidateAnchor(upperLeftRow, upperLeftColumn, lowerRightRow, lowerRightColumn);
    if (fileName.empty()) {
        throw CellsException("File name must be non-empty.");
    }

    const std::filesystem::path filePath = std::filesystem::u8path(std::string(fileName));
    std::ifstream input(filePath, std::ios::binary);
    if (!input.is_open()) {
        throw CellsException("Unable to open image file '" + std::string(fileName) + "'.");
    }

    std::vector<std::uint8_t> data(
        (std::istreambuf_iterator<char>(input)),
        std::istreambuf_iterator<char>());
    if (input.bad()) {
        throw CellsException("Failed to read image file '" + std::string(fileName) + "'.");
    }
    if (data.empty()) {
        throw CellsException("Image file '" + std::string(fileName) + "' is empty.");
    }

    const int index = Add(upperLeftRow, upperLeftColumn, lowerRightRow, lowerRightColumn, std::move(data));

    std::string ext = filePath.extension().u8string();
    if (!ext.empty() && ext[0] == '.') {
        ext.erase(0, 1);
    }
    ext = AsciiToLower(ext);
    if (!ext.empty()) {
        if (ext == "jpg") {
            ext = "jpeg";
        }
        _models[static_cast<std::size_t>(index)]->SetImageExtension(std::move(ext));
    }

    return index;
}

void PictureCollection::RemoveAt(int index)
{
    if (index < 0 || index >= static_cast<int>(_models.size())) {
        throw CellsException("Picture index " + std::to_string(index) + " is out of range.");
    }
    _models.erase(_models.begin() + index);
}

void PictureCollection::Clear() noexcept
{
    _models.clear();
}

}}  // namespace Aspose::Cells_FOSS
