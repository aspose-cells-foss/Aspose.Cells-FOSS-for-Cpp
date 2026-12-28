#pragma once

#include <cstdint>
#include <string>
#include <utility>

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

/// Represents the internal model for a drawing object (shape) anchored to a worksheet.
/// Row and column values are zero-based. EMU offset values are in English Metric Units.
class ShapeModel final {
public:
    ShapeModel() = default;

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

    const std::string& GetGeometryType() const noexcept { return _geometryType; }
    void SetGeometryType(std::string value) { _geometryType = std::move(value); }

    const std::string& GetRawStyleXml() const noexcept { return _rawStyleXml; }
    void SetRawStyleXml(std::string value) { _rawStyleXml = std::move(value); }

    const std::string& GetRawTxBodyXml() const noexcept { return _rawTxBodyXml; }
    void SetRawTxBodyXml(std::string value) { _rawTxBodyXml = std::move(value); }

    const std::string& GetRawElementXml() const noexcept { return _rawElementXml; }
    void SetRawElementXml(std::string value) { _rawElementXml = std::move(value); }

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
    std::string _geometryType = "rect";
    std::string _rawStyleXml;
    std::string _rawTxBodyXml;
    std::string _rawElementXml;
};

}}}  // namespace Aspose::Cells_FOSS::Core
