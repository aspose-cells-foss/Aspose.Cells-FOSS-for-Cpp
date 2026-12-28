#pragma once

#include <memory>
#include <optional>
#include <string_view>
#include <vector>

#include "aspose/cells_foss/Comment.h"

namespace Aspose {
namespace Cells_FOSS {

namespace Core {
class CommentModel;
}  // namespace Core

/// Represents the collection of comments (legacy notes) on a worksheet.
class CommentCollection final {
public:
    explicit CommentCollection(std::vector<std::shared_ptr<Core::CommentModel>>& models);

    /// Gets the number of comments on the worksheet.
    int GetCount() const noexcept;

    /// Gets the comment at the specified zero-based index.
    /// Throws CellsException if index is out of range.
    Comment operator[](int index) const;

    /// Gets the comment at the given A1-style cell reference, or std::nullopt if none exists.
    std::optional<Comment> operator[](std::string_view cellName) const;

    /// Adds an empty comment at the given zero-based cell coordinates and returns it.
    /// Throws CellsException if coordinates are out of Excel bounds or a comment already exists there.
    Comment Add(int row, int column);

    /// Adds an empty comment at the given A1-style cell reference and returns it.
    /// Throws CellsException if cellName is invalid or a comment already exists there.
    Comment Add(std::string_view cellName);

    /// Removes the comment at the given zero-based index.
    /// Throws CellsException if index is out of range.
    void RemoveAt(int index);

    /// Removes the comment at the given A1-style cell reference. No-op if invalid or not found.
    void RemoveAt(std::string_view cellName);

    /// Removes all comments from the worksheet.
    void Clear() noexcept;

private:
    std::vector<std::shared_ptr<Core::CommentModel>>& _models;
};

}}  // namespace Aspose::Cells_FOSS
