#pragma once

#include "aspose/cells_foss/ImageType.h"

#include <cstdint>
#include <memory>
#include <string>
#include <string_view>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

namespace Core {
class PictureModel;
}  // namespace Core

/// Represents a picture (image) anchored to a worksheet.
class Picture final {
public:
    explicit Picture(std::shared_ptr<Core::PictureModel> model);

    /// Gets or sets the display name of the picture.
    std::string GetName() const;
    void SetName(std::string_view value);

    /// Gets or sets the zero-based row index of the upper-left anchor cell.
    /// Throws CellsException if value is negative.
    int GetUpperLeftRow() const noexcept;
    void SetUpperLeftRow(int value);

    /// Gets or sets the zero-based column index of the upper-left anchor cell.
    /// Throws CellsException if value is negative.
    int GetUpperLeftColumn() const noexcept;
    void SetUpperLeftColumn(int value);

    /// Gets or sets the zero-based row index of the lower-right anchor cell.
    int GetLowerRightRow() const noexcept;
    void SetLowerRightRow(int value);

    /// Gets or sets the zero-based column index of the lower-right anchor cell.
    int GetLowerRightColumn() const noexcept;
    void SetLowerRightColumn(int value);

    /// Gets the image format derived from the image extension.
    ImageType GetImageType() const noexcept;

    /// Gets or sets the raw binary bytes of the image.
    /// Setting this throws CellsException if empty and auto-updates ImageType from magic bytes.
    const std::vector<std::uint8_t>& GetData() const noexcept;
    void SetData(std::vector<std::uint8_t> value);

private:
    std::shared_ptr<Core::PictureModel> _model;
};

}}  // namespace Aspose::Cells_FOSS
