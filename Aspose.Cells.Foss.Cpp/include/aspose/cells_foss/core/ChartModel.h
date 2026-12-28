#pragma once

#include "aspose/cells_foss/ChartType.h"

#include <cstdint>
#include <string>
#include <utility>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

/// Represents a companion file (style, colors, user shapes, image) linked from a chart's .rels file.
class ChartCompanionFile final {
public:
    ChartCompanionFile() = default;

    const std::string& GetRelationshipId() const noexcept { return _relationshipId; }
    void SetRelationshipId(std::string value) { _relationshipId = std::move(value); }

    const std::string& GetRelationshipType() const noexcept { return _relationshipType; }
    void SetRelationshipType(std::string value) { _relationshipType = std::move(value); }

    const std::string& GetFileName() const noexcept { return _fileName; }
    void SetFileName(std::string value) { _fileName = std::move(value); }

    const std::string& GetRawContent() const noexcept { return _rawContent; }
    void SetRawContent(std::string value)
    {
        _rawContent = std::move(value);
        _hasBinaryContent = false;
        _binaryContent.clear();
    }

    bool HasBinaryContent() const noexcept { return _hasBinaryContent; }

    const std::vector<std::uint8_t>& GetBinaryContent() const noexcept { return _binaryContent; }
    void SetBinaryContent(std::vector<std::uint8_t> value)
    {
        _binaryContent = std::move(value);
        _hasBinaryContent = true;
        _rawContent.clear();
    }

private:
    std::string _relationshipId;
    std::string _relationshipType;
    std::string _fileName;
    std::string _rawContent;
    std::vector<std::uint8_t> _binaryContent;
    bool _hasBinaryContent = false;
};

/// Represents a chart embedded in a worksheet drawing layer.
class ChartModel final {
public:
    ChartModel() = default;

    const std::string& GetName() const noexcept { return _name; }
    void SetName(std::string value) { _name = std::move(value); }

    ChartType GetChartType() const noexcept { return _chartType; }
    void SetChartType(ChartType value) noexcept { _chartType = value; }

    int GetUpperLeftRow() const noexcept { return _upperLeftRow; }
    void SetUpperLeftRow(int value) noexcept { _upperLeftRow = value; }

    int GetUpperLeftColumn() const noexcept { return _upperLeftColumn; }
    void SetUpperLeftColumn(int value) noexcept { _upperLeftColumn = value; }

    std::int64_t GetUpperLeftRowOffset() const noexcept { return _upperLeftRowOffset; }
    void SetUpperLeftRowOffset(std::int64_t value) noexcept { _upperLeftRowOffset = value; }

    std::int64_t GetUpperLeftColumnOffset() const noexcept { return _upperLeftColumnOffset; }
    void SetUpperLeftColumnOffset(std::int64_t value) noexcept { _upperLeftColumnOffset = value; }

    int GetLowerRightRow() const noexcept { return _lowerRightRow; }
    void SetLowerRightRow(int value) noexcept { _lowerRightRow = value; }

    int GetLowerRightColumn() const noexcept { return _lowerRightColumn; }
    void SetLowerRightColumn(int value) noexcept { _lowerRightColumn = value; }

    std::int64_t GetLowerRightRowOffset() const noexcept { return _lowerRightRowOffset; }
    void SetLowerRightRowOffset(std::int64_t value) noexcept { _lowerRightRowOffset = value; }

    std::int64_t GetLowerRightColumnOffset() const noexcept { return _lowerRightColumnOffset; }
    void SetLowerRightColumnOffset(std::int64_t value) noexcept { _lowerRightColumnOffset = value; }

    std::int64_t GetExtentCx() const noexcept { return _extentCx; }
    void SetExtentCx(std::int64_t value) noexcept { _extentCx = value; }

    std::int64_t GetExtentCy() const noexcept { return _extentCy; }
    void SetExtentCy(std::int64_t value) noexcept { _extentCy = value; }

    const std::string& GetRawChartXml() const noexcept { return _rawChartXml; }
    void SetRawChartXml(std::string value) { _rawChartXml = std::move(value); }

    const std::string& GetRawGraphicFrameXml() const noexcept { return _rawGraphicFrameXml; }
    void SetRawGraphicFrameXml(std::string value) { _rawGraphicFrameXml = std::move(value); }

    const std::string& GetOriginalRId() const noexcept { return _originalRId; }
    void SetOriginalRId(std::string value) { _originalRId = std::move(value); }

    bool GetIsChartEx() const noexcept { return _isChartEx; }
    void SetIsChartEx(bool value) noexcept { _isChartEx = value; }

    const std::vector<ChartCompanionFile>& GetCompanionFiles() const noexcept { return _companionFiles; }
    std::vector<ChartCompanionFile>& GetCompanionFiles() noexcept { return _companionFiles; }

private:
    std::string _name;
    ChartType _chartType = ChartType::Unknown;
    int _upperLeftRow = 0;
    int _upperLeftColumn = 0;
    std::int64_t _upperLeftRowOffset = 0;
    std::int64_t _upperLeftColumnOffset = 0;
    int _lowerRightRow = 0;
    int _lowerRightColumn = 0;
    std::int64_t _lowerRightRowOffset = 0;
    std::int64_t _lowerRightColumnOffset = 0;
    std::int64_t _extentCx = 0;
    std::int64_t _extentCy = 0;
    std::string _rawChartXml;
    std::string _rawGraphicFrameXml;
    std::string _originalRId;
    bool _isChartEx = false;
    std::vector<ChartCompanionFile> _companionFiles;
};

}}}  // namespace Aspose::Cells_FOSS::Core
