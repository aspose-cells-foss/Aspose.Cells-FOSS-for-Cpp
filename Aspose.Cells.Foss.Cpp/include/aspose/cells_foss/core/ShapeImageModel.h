#pragma once

#include <cstdint>
#include <string>
#include <utility>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

/// Represents an image embedded inside a shape or group-shape raw XML
/// (not a top-level worksheet picture), preserved so r:embed references stay valid on save.
class ShapeImageModel final {
public:
    ShapeImageModel() = default;

    const std::string& GetOriginalRId() const noexcept { return _originalRId; }
    void SetOriginalRId(std::string value) { _originalRId = std::move(value); }

    const std::string& GetExtension() const noexcept { return _extension; }
    void SetExtension(std::string value) { _extension = std::move(value); }

    const std::vector<std::uint8_t>& GetImageData() const noexcept { return _imageData; }
    std::vector<std::uint8_t>& GetImageData() noexcept { return _imageData; }
    void SetImageData(std::vector<std::uint8_t> value) { _imageData = std::move(value); }

private:
    std::string _originalRId;
    std::string _extension;
    std::vector<std::uint8_t> _imageData;
};

}}}  // namespace Aspose::Cells_FOSS::Core
