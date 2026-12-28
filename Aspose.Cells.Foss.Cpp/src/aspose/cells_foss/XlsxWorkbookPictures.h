#pragma once

#include "aspose/cells_foss/AutoShapeType.h"
#include "aspose/cells_foss/ImageType.h"
#include "aspose/cells_foss/XmlDocument.h"
#include "aspose/cells_foss/XmlElement.h"

#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

namespace Core {
class WorksheetModel;
}  // namespace Core

/// Internal serializer and helpers for worksheet drawings (pictures, shapes, charts, ChartEx).
class XlsxWorkbookPictures {
public:
    XlsxWorkbookPictures() = delete;

    // -----------------------------------------------------------------------
    // Relationship and content type constants
    // -----------------------------------------------------------------------

    static inline const std::string DrawingRelationshipType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";

    static inline const std::string ImageRelationshipType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

    static inline const std::string DrawingContentType =
        "application/vnd.openxmlformats-officedocument.drawing+xml";

    static inline const std::string ChartRelationshipType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";

    static inline const std::string ChartContentType =
        "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

    static inline const std::string ChartExRelationshipType =
        "http://schemas.microsoft.com/office/2014/relationships/chartEx";

    static inline const std::string ChartExContentType =
        "application/vnd.ms-office.chartex+xml";

    static inline const std::string ChartStyleContentType =
        "application/vnd.ms-office.chartstyle+xml";

    static inline const std::string ChartColorStyleContentType =
        "application/vnd.ms-office.chartcolorstyle+xml";

    static inline const std::string ChartGraphicDataUri =
        "http://schemas.openxmlformats.org/drawingml/2006/chart";

    static inline const std::string ChartExGraphicDataUri =
        "http://schemas.microsoft.com/office/drawing/2014/chartex";

    static inline const std::string ChartStyleRelationshipType =
        "http://schemas.microsoft.com/office/2011/relationships/chartStyle";

    static inline const std::string ChartColorStyleRelationshipType =
        "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle";

    static inline const std::string ChartUserShapesRelationshipType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes";

    static inline const std::string ChartUserShapesContentType =
        "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml";

    // -----------------------------------------------------------------------
    // XML namespaces
    // -----------------------------------------------------------------------

    static inline const XNamespace XdrNs =
        XNamespace("http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing");

    static inline const XNamespace ANs =
        XNamespace("http://schemas.openxmlformats.org/drawingml/2006/main");

    static inline const XNamespace ChartNs =
        XNamespace("http://schemas.openxmlformats.org/drawingml/2006/chart");

    static inline const XNamespace ChartExNs =
        XNamespace("http://schemas.microsoft.com/office/drawing/2014/chartex");

    static inline const XNamespace McNs =
        XNamespace("http://schemas.openxmlformats.org/markup-compatibility/2006");

    // -----------------------------------------------------------------------
    // Image & shape mapping helpers
    // -----------------------------------------------------------------------

    static ImageType ImageTypeFromExtension(std::string_view extension) noexcept;
    static std::string DetectImageExtension(const std::vector<std::uint8_t>& data);
    static std::string ContentTypeFromExtension(std::string_view extension);

    static std::string AutoShapeTypeToGeometry(AutoShapeType type);
    static AutoShapeType GeometryToAutoShapeType(std::string_view prst) noexcept;

    // -----------------------------------------------------------------------
    // Drawing & chart serialization helpers
    // -----------------------------------------------------------------------

    static XmlDocument BuildDrawingDocument(const Core::WorksheetModel& worksheet);

    static std::string NormalizeChartXmlForSave(const std::string& rawChartXml);

    static std::string GetCompanionContentType(std::string_view relationshipType);

    static std::string RenumberCompanionFileName(std::string_view originalName, int globalNumber);

    static std::string ResolveCompanionPath(std::string_view renumberedTarget);

    static std::string BuildChartCompanionImageFileName(
        std::string_view originalTarget,
        int globalChartNumber,
        std::string_view relationshipId);

    static std::string GetCompanionFileExtension(std::string_view target);
};

}}  // namespace Aspose::Cells_FOSS
