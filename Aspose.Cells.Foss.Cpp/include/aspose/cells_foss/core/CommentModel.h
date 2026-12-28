#pragma once

#include <optional>
#include <string>
#include <utility>

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

/// Represents the internal model for a worksheet comment (legacy note).
/// Row and column values are zero-based.
class CommentModel final {
public:
    CommentModel() = default;

    int GetRow() const noexcept { return _row; }
    void SetRow(int value) noexcept { _row = value; }

    int GetColumn() const noexcept { return _column; }
    void SetColumn(int value) noexcept { _column = value; }

    const std::string& GetAuthor() const noexcept { return _author; }
    void SetAuthor(std::string value) { _author = std::move(value); }

    const std::string& GetNote() const noexcept { return _note; }
    void SetNote(std::string value) { _note = std::move(value); }

    bool GetIsVisible() const noexcept { return _isVisible; }
    void SetIsVisible(bool value) noexcept { _isVisible = value; }

    int GetWidth() const noexcept { return _width; }
    void SetWidth(int value) noexcept { _width = value; }

    int GetHeight() const noexcept { return _height; }
    void SetHeight(int value) noexcept { _height = value; }

    const std::optional<std::string>& GetRawVmlShapeXml() const noexcept { return _rawVmlShapeXml; }
    void SetRawVmlShapeXml(std::optional<std::string> value) { _rawVmlShapeXml = std::move(value); }

    int GetOriginalRow() const noexcept { return _originalRow; }
    void SetOriginalRow(int value) noexcept { _originalRow = value; }

    int GetOriginalColumn() const noexcept { return _originalColumn; }
    void SetOriginalColumn(int value) noexcept { _originalColumn = value; }

    bool GetOriginalIsVisible() const noexcept { return _originalIsVisible; }
    void SetOriginalIsVisible(bool value) noexcept { _originalIsVisible = value; }

    int GetOriginalWidth() const noexcept { return _originalWidth; }
    void SetOriginalWidth(int value) noexcept { _originalWidth = value; }

    int GetOriginalHeight() const noexcept { return _originalHeight; }
    void SetOriginalHeight(int value) noexcept { _originalHeight = value; }

private:
    int _row = 0;
    int _column = 0;
    std::string _author;
    std::string _note;
    bool _isVisible = false;
    int _width = 129;
    int _height = 75;
    std::optional<std::string> _rawVmlShapeXml;
    int _originalRow = 0;
    int _originalColumn = 0;
    bool _originalIsVisible = false;
    int _originalWidth = 129;
    int _originalHeight = 75;
};

}}}  // namespace Aspose::Cells_FOSS::Core
