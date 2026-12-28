#pragma once

#include <string>
#include <utility>

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

/// <summary>
/// Holds the raw XML for one external link part and its companion rels file.
/// Both are preserved verbatim on round-trip.
/// </summary>
class ExternalLinkModel final {
public:
    ExternalLinkModel() = default;

    /// <summary>
    /// Gets or sets the verbatim XML content of xl/externalLinks/externalLink{N}.xml.
    /// </summary>
    const std::string& GetRawXml() const noexcept { return _rawXml; }
    void SetRawXml(std::string value) { _rawXml = std::move(value); }

    /// <summary>
    /// Gets or sets the verbatim XML content of the external link's own .rels file,
    /// or empty if that file was absent.
    /// </summary>
    const std::string& GetRawRelsXml() const noexcept { return _rawRelsXml; }
    void SetRawRelsXml(std::string value) { _rawRelsXml = std::move(value); }

private:
    std::string _rawXml;
    std::string _rawRelsXml;
};

}}}  // namespace Aspose::Cells_FOSS::Core
