#pragma once

#include <cstdint>
#include <string>
#include <utility>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

/// Represents the internal model for an image (picture) anchored to a worksheet.
/// Row and column values are zero-based. EMU offset values are in English Metric Units.
class PictureModel final {
public:
    PictureModel() = default;

    const std::string& GetName() const noexcept { return _name; }
    void SetName(std::string value) { _name = std::move(value); }

    int GetUpperLeftRow() const noexcept { return _upperLeftRow; }
    void SetUpperLeftRow(int value) noexcept { _upperLeftRow = value; }

    int GetUpperLeftColumn() const noexcept { return _upperLeftColumn; }
    void SetUpperLeftColumn(int value) noexcept { _upperLeftColumn = value; }

    std::int64_t GetUpperLeftColumnOffset() const noexcept { return _upperLeftColumnOffset; }
    void SetUpperLeftColumnOffset(std::int64_t value) noexcept { _upperLeftColumnOffset = value; }

    std::int64_t GetUpperLeftRowOffset() const noexcept { return _upperLeftRowOffset; }
    void SetUpperLeftRowOffset(std::int64_t value) noexcept { _upperLeftRowOffset = value; }

    int GetLowerRightRow() const noexcept { return _lowerRightRow; }
    void SetLowerRightRow(int value) noexcept { _lowerRightRow = value; }

    int GetLowerRightColumn() const noexcept { return _lowerRightColumn; }
    void SetLowerRightColumn(int value) noexcept { _lowerRightColumn = value; }

    std::int64_t GetLowerRightColumnOffset() const noexcept { return _lowerRightColumnOffset; }
    void SetLowerRightColumnOffset(std::int64_t value) noexcept { _lowerRightColumnOffset = value; }

    std::int64_t GetLowerRightRowOffset() const noexcept { return _lowerRightRowOffset; }
    void SetLowerRightRowOffset(std::int64_t value) noexcept { _lowerRightRowOffset = value; }

    std::int64_t GetExtentCx() const noexcept { return _extentCx; }
    void SetExtentCx(std::int64_t value) noexcept { _extentCx = value; }

    std::int64_t GetExtentCy() const noexcept { return _extentCy; }
    void SetExtentCy(std::int64_t value) noexcept { _extentCy = value; }

    const std::string& GetImageExtension() const noexcept { return _imageExtension; }
    void SetImageExtension(std::string value) { _imageExtension = std::move(value); }

    const std::vector<std::uint8_t>& GetImageData() const noexcept { return _imageData; }
    std::vector<std::uint8_t>& GetImageData() noexcept { return _imageData; }
    void SetImageData(std::vector<std::uint8_t> value) { _imageData = std::move(value); }

    const std::string& GetOriginalRId() const noexcept { return _originalRId; }
    void SetOriginalRId(std::string value) { _originalRId = std::move(value); }

private:
    std::string _name;
    int _upperLeftRow = 0;
    int _upperLeftColumn = 0;
    std::int64_t _upperLeftColumnOffset = 0;
    std::int64_t _upperLeftRowOffset = 0;
    int _lowerRightRow = 0;
    int _lowerRightColumn = 0;
    std::int64_t _lowerRightColumnOffset = 0;
    std::int64_t _lowerRightRowOffset = 0;
    std::int64_t _extentCx = 0;
    std::int64_t _extentCy = 0;
    std::string _imageExtension = "jpeg";
    std::vector<std::uint8_t> _imageData;
    std::string _originalRId;
};

}}}  // namespace Aspose::Cells_FOSS::Core
