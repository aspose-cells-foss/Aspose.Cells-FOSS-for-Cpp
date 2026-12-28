#pragma once

#include <string>
#include <utility>

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

/// Represents a preserved relationship from a worksheet drawing part that is referenced
/// by raw shape XML and must survive round-trip save.
class DrawingRelationshipModel final {
public:
    DrawingRelationshipModel() = default;

    const std::string& GetOriginalRId() const noexcept { return _originalRId; }
    void SetOriginalRId(std::string value) { _originalRId = std::move(value); }

    const std::string& GetRelationshipType() const noexcept { return _relationshipType; }
    void SetRelationshipType(std::string value) { _relationshipType = std::move(value); }

    const std::string& GetTarget() const noexcept { return _target; }
    void SetTarget(std::string value) { _target = std::move(value); }

    const std::string& GetTargetMode() const noexcept { return _targetMode; }
    void SetTargetMode(std::string value) { _targetMode = std::move(value); }

private:
    std::string _originalRId;
    std::string _relationshipType;
    std::string _target;
    std::string _targetMode;
};

}}}  // namespace Aspose::Cells_FOSS::Core
