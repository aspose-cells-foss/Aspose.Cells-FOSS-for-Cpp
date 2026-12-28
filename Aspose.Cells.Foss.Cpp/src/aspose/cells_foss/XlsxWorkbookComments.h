#pragma once

#include "aspose/cells_foss/XmlDocument.h"
#include "aspose/cells_foss/ZipArchive.h"
#include "aspose/cells_foss/core/CommentModel.h"
#include "aspose/cells_foss/core/WorksheetModel.h"

#include <memory>
#include <string>
#include <string_view>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

/// Internal XLSX writer for legacy worksheet comments (xl/commentsN.xml and xl/drawings/vmlDrawingN.vml).
class XlsxWorkbookComments final {
public:
    XlsxWorkbookComments() = delete;

    static inline const std::string CommentsRelationshipType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";

    static inline const std::string VmlDrawingRelationshipType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";

    static inline const std::string CommentsContentType =
        "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";

    static inline const std::string VmlDrawingContentType =
        "application/vnd.openxmlformats-officedocument.vmlDrawing";

    /// Builds xl/commentsN.xml for the worksheet.
    static XmlDocument BuildCommentsDocument(const Core::WorksheetModel& worksheet);

    /// Writes xl/drawings/vmlDrawingN.vml into the archive.
    static void WriteVmlDrawing(
        ZipArchive& archive,
        const Core::WorksheetModel& worksheet,
        std::string_view vmlPartPath);

    /// Formats pixel size into points (pixels * 0.75) using invariant culture ("0.##").
    static std::string FormatPt(int pixels);

    /// Returns a copy of comments sorted ascending by (Row, Column).
    static std::vector<std::shared_ptr<Core::CommentModel>> SortComments(
        const std::vector<std::shared_ptr<Core::CommentModel>>& comments);
};

}}  // namespace Aspose::Cells_FOSS
