#pragma once

#include "aspose/cells_foss/ChartType.h"

#include <string>
#include <string_view>

namespace Aspose {
namespace Cells_FOSS {

/// Builds minimal OOXML chart XML documents for the 18 supported programmatic ChartType values.
class ChartXmlTemplates {
public:
    ChartXmlTemplates() = delete;

    /// Returns true if programmatic chart creation is supported for the given type.
    static bool IsSupported(ChartType type) noexcept;

    /// Builds a valid OOXML c:chartSpace document for the given chart type, data range, and title.
    /// Throws UnsupportedFeatureException for ChartEx types or Unknown.
    static std::string Build(ChartType type, std::string_view dataRange, std::string_view chartTitle);
};

}}  // namespace Aspose::Cells_FOSS
