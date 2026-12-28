#pragma once

#include "aspose/cells_foss/Picture.h"

#include <cstdint>
#include <iosfwd>
#include <memory>
#include <string_view>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

namespace Core {
class PictureModel;
}  // namespace Core

/// Represents the collection of pictures anchored to a worksheet.
class PictureCollection final {
public:
    explicit PictureCollection(std::vector<std::shared_ptr<Core::PictureModel>>& models);

    /// Gets the number of pictures on the worksheet.
    int GetCount() const noexcept;

    /// Gets the picture at the specified zero-based index.
    /// Throws CellsException if index is out of range.
    Picture operator[](int index) const;

    /// Adds a picture from raw image bytes and returns its zero-based index.
    /// Throws CellsException if anchor bounds are invalid or imageData is empty.
    int Add(int upperLeftRow,
            int upperLeftColumn,
            int lowerRightRow,
            int lowerRightColumn,
            std::vector<std::uint8_t> imageData);

    /// Adds a picture by reading bytes from a stream and returns its zero-based index.
    /// Throws CellsException if anchor bounds are invalid or the stream is bad/empty.
    int Add(int upperLeftRow,
            int upperLeftColumn,
            int lowerRightRow,
            int lowerRightColumn,
            std::istream& stream);

    /// Adds a picture from a UTF-8 file path and returns its zero-based index.
    /// Throws CellsException if anchor bounds are invalid, the path is empty,
    /// the file cannot be opened, or the file is empty.
    int Add(int upperLeftRow,
            int upperLeftColumn,
            int lowerRightRow,
            int lowerRightColumn,
            std::string_view fileName);

    /// Removes the picture at the specified zero-based index.
    /// Throws CellsException if index is out of range.
    void RemoveAt(int index);

    /// Removes all pictures from the worksheet.
    void Clear() noexcept;

private:
    std::vector<std::shared_ptr<Core::PictureModel>>& _models;
};

}}  // namespace Aspose::Cells_FOSS
