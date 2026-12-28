#pragma once

#include <memory>
#include <string>
#include <string_view>

namespace Aspose {
namespace Cells_FOSS {

namespace Core {
class CommentModel;
}  // namespace Core

/// Represents a worksheet comment (legacy note) anchored to a single cell.
class Comment final {
public:
    explicit Comment(std::shared_ptr<Core::CommentModel> model);

    /// Gets the zero-based row index of the annotated cell.
    int GetRow() const noexcept;

    /// Gets the zero-based column index of the annotated cell.
    int GetColumn() const noexcept;

    /// Gets or sets the comment author name.
    std::string GetAuthor() const;
    void SetAuthor(std::string_view value);

    /// Gets or sets the plain-text note content of the comment.
    std::string GetNote() const;
    void SetNote(std::string_view value);

    /// Gets or sets whether the comment box is always visible.
    bool GetIsVisible() const noexcept;
    void SetIsVisible(bool value) noexcept;

    /// Gets or sets the comment box width in pixels (default 129).
    /// Throws CellsException if value is less than 1.
    int GetWidth() const noexcept;
    void SetWidth(int value);

    /// Gets or sets the comment box height in pixels (default 75).
    /// Throws CellsException if value is less than 1.
    int GetHeight() const noexcept;
    void SetHeight(int value);

private:
    std::shared_ptr<Core::CommentModel> _model;
};

}}  // namespace Aspose::Cells_FOSS
