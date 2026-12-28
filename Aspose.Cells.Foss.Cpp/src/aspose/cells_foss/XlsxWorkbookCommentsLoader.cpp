#include "XlsxWorkbookCommentsLoader.h"
#include "XlsxWorkbookComments.h"

#include "aspose/cells_foss/LoadIssue.h"
#include "aspose/cells_foss/XmlDocument.h"
#include "aspose/cells_foss/XmlElement.h"
#include "aspose/cells_foss/XlsxWorkbookArchiveHelpers.h"
#include "aspose/cells_foss/XlsxWorkbookSerializerCommon.h"
#include "aspose/cells_foss/core/CellAddress.h"
#include "aspose/cells_foss/core/CommentModel.h"
#include "aspose/cells_foss/core/InvariantNumber.h"

#include <cctype>
#include <cmath>
#include <cstdint>
#include <memory>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

namespace {

const XNamespace& MainNs = XlsxWorkbookSerializerCommon::MainNs;

bool IsNullOrWhiteSpace(std::string_view value) noexcept
{
    return value.find_first_not_of(" \t\n\r\f\v") == std::string_view::npos;
}

std::string_view TrimAscii(std::string_view sv) noexcept
{
    while (!sv.empty() && std::isspace(static_cast<unsigned char>(sv.front()))) {
        sv.remove_prefix(1);
    }
    while (!sv.empty() && std::isspace(static_cast<unsigned char>(sv.back()))) {
        sv.remove_suffix(1);
    }
    return sv;
}

bool EqualsIgnoreCaseAscii(std::string_view left, std::string_view right) noexcept
{
    if (left.size() != right.size()) {
        return false;
    }
    for (std::size_t i = 0; i < left.size(); ++i) {
        if (std::tolower(static_cast<unsigned char>(left[i])) !=
            std::tolower(static_cast<unsigned char>(right[i]))) {
            return false;
        }
    }
    return true;
}

std::string GetWorksheetRelsUri(std::string_view worksheetUri)
{
    while (!worksheetUri.empty() && worksheetUri.front() == '/') {
        worksheetUri.remove_prefix(1);
    }
    const auto slashIndex = worksheetUri.rfind('/');
    const std::string directory =
        slashIndex != std::string_view::npos
            ? std::string(worksheetUri.substr(0, slashIndex + 1))
            : std::string();
    const std::string fileName =
        slashIndex != std::string_view::npos
            ? std::string(worksheetUri.substr(slashIndex + 1))
            : std::string(worksheetUri);
    return "/" + directory + "_rels/" + fileName + ".rels";
}

std::int64_t MakeCellKey(int row, int column) noexcept
{
    return (static_cast<std::int64_t>(row) << 20) | static_cast<std::int64_t>(column);
}

int RoundHalfToEvenClamped(double value) noexcept
{
    if (!std::isfinite(value) || value <= 0.0) {
        return 0;
    }
    if (value >= 100000.0) {
        return 100000;
    }
    const double floorVal = std::floor(value);
    const double diff = value - floorVal;
    double rounded = floorVal;
    if (diff > 0.5) {
        rounded = floorVal + 1.0;
    } else if (diff == 0.5) {
        if (std::fmod(floorVal, 2.0) != 0.0) {
            rounded = floorVal + 1.0;
        }
    }
    int result = static_cast<int>(rounded);
    if (result < 1) {
        result = 1;
    } else if (result > 100000) {
        result = 100000;
    }
    return result;
}

std::size_t FindStartTagEnd(std::string_view text, std::size_t startPos) noexcept
{
    char quote = '\0';
    for (std::size_t i = startPos; i < text.size(); ++i) {
        const char ch = text[i];
        if (quote != '\0') {
            if (ch == quote) {
                quote = '\0';
            }
            continue;
        }
        if (ch == '"' || ch == '\'') {
            quote = ch;
            continue;
        }
        if (ch == '>') {
            return i;
        }
    }
    return std::string_view::npos;
}

bool TryExtractAttributeInStartTag(
    std::string_view xml,
    std::size_t tagStart,
    std::size_t tagEnd,
    std::string_view targetAttrName,
    std::string_view& outValue) noexcept
{
    if (tagEnd == std::string_view::npos || tagEnd >= xml.size() || tagStart >= tagEnd) {
        return false;
    }

    std::size_t pos = tagStart;
    if (xml[pos] == '<') {
        ++pos;
    }
    while (pos < tagEnd && !std::isspace(static_cast<unsigned char>(xml[pos])) && xml[pos] != '/') {
        ++pos;
    }

    while (pos < tagEnd) {
        while (pos < tagEnd && std::isspace(static_cast<unsigned char>(xml[pos]))) {
            ++pos;
        }
        if (pos >= tagEnd || xml[pos] == '/' || xml[pos] == '>') {
            break;
        }

        const std::size_t nameStart = pos;
        while (pos < tagEnd &&
               !std::isspace(static_cast<unsigned char>(xml[pos])) &&
               xml[pos] != '=' && xml[pos] != '/' && xml[pos] != '>') {
            ++pos;
        }
        const std::string_view attrName = xml.substr(nameStart, pos - nameStart);

        while (pos < tagEnd && std::isspace(static_cast<unsigned char>(xml[pos]))) {
            ++pos;
        }

        if (pos >= tagEnd || xml[pos] != '=') {
            continue;
        }
        ++pos;

        while (pos < tagEnd && std::isspace(static_cast<unsigned char>(xml[pos]))) {
            ++pos;
        }

        if (pos >= tagEnd || (xml[pos] != '"' && xml[pos] != '\'')) {
            continue;
        }

        const char quote = xml[pos++];
        const std::size_t valStart = pos;
        const std::size_t valEnd = xml.find(quote, valStart);
        if (valEnd == std::string_view::npos || valEnd > tagEnd) {
            break;
        }

        if (EqualsIgnoreCaseAscii(attrName, targetAttrName)) {
            outValue = xml.substr(valStart, valEnd - valStart);
            return true;
        }

        pos = valEnd + 1;
    }

    return false;
}

/// Preserves original <xml ...> root start tag when extra xmlns:* declarations exist,
/// ensuring standard xmlns:v, xmlns:o, xmlns:x are always present.
std::string ExtractPreservedVmlRootStartTag(std::string_view vmlText)
{
    std::size_t pos = 0;
    while (true) {
        const std::size_t idx = vmlText.find("<xml", pos);
        if (idx == std::string_view::npos) {
            return {};
        }
        const std::size_t after = idx + 4;
        if (after >= vmlText.size()) {
            return {};
        }
        const char next = vmlText[after];
        if (next == ' ' || next == '>' || next == '\r' || next == '\n' || next == '\t') {
            const std::size_t tagEnd = FindStartTagEnd(vmlText, idx);
            if (tagEnd == std::string_view::npos) {
                return {};
            }

            std::string_view tagView = vmlText.substr(idx, tagEnd - idx + 1);
            // Parse xmlns:* attributes from the root tag.
            std::vector<std::pair<std::string, std::string>> extraXmlns;
            bool hasV = false;
            bool hasO = false;
            bool hasX = false;

            std::size_t scan = 4;
            const std::size_t endLimit = tagView.size() - 1;
            while (scan < endLimit) {
                while (scan < endLimit && std::isspace(static_cast<unsigned char>(tagView[scan]))) {
                    ++scan;
                }
                if (scan >= endLimit || tagView[scan] == '/') {
                    break;
                }
                const std::size_t nStart = scan;
                while (scan < endLimit &&
                       !std::isspace(static_cast<unsigned char>(tagView[scan])) &&
                       tagView[scan] != '=' && tagView[scan] != '/') {
                    ++scan;
                }
                const std::string_view attrName = tagView.substr(nStart, scan - nStart);
                while (scan < endLimit && std::isspace(static_cast<unsigned char>(tagView[scan]))) {
                    ++scan;
                }
                if (scan >= endLimit || tagView[scan] != '=') {
                    continue;
                }
                ++scan;
                while (scan < endLimit && std::isspace(static_cast<unsigned char>(tagView[scan]))) {
                    ++scan;
                }
                if (scan >= endLimit || (tagView[scan] != '"' && tagView[scan] != '\'')) {
                    continue;
                }
                const char q = tagView[scan++];
                const std::size_t vStart = scan;
                const std::size_t vEnd = tagView.find(q, vStart);
                if (vEnd == std::string_view::npos || vEnd >= endLimit) {
                    break;
                }
                const std::string_view attrVal = tagView.substr(vStart, vEnd - vStart);
                scan = vEnd + 1;

                if (attrName == "xmlns:v") {
                    hasV = true;
                } else if (attrName == "xmlns:o") {
                    hasO = true;
                } else if (attrName == "xmlns:x") {
                    hasX = true;
                } else if (attrName.size() >= 6 && attrName.compare(0, 6, "xmlns:") == 0) {
                    extraXmlns.emplace_back(std::string(attrName), std::string(attrVal));
                }
            }

            if (extraXmlns.empty()) {
                return {};
            }

            std::string rebuilt = "<xml";
            if (!hasV) {
                rebuilt += " xmlns:v=\"urn:schemas-microsoft-com:vml\"";
            } else {
                std::string_view vVal;
                TryExtractAttributeInStartTag(tagView, 0, endLimit, "xmlns:v", vVal);
                rebuilt += " xmlns:v=\"";
                rebuilt.append(vVal.data(), vVal.size());
                rebuilt += "\"";
            }
            if (!hasO) {
                rebuilt += " xmlns:o=\"urn:schemas-microsoft-com:office:office\"";
            } else {
                std::string_view oVal;
                TryExtractAttributeInStartTag(tagView, 0, endLimit, "xmlns:o", oVal);
                rebuilt += " xmlns:o=\"";
                rebuilt.append(oVal.data(), oVal.size());
                rebuilt += "\"";
            }
            if (!hasX) {
                rebuilt += " xmlns:x=\"urn:schemas-microsoft-com:office:excel\"";
            } else {
                std::string_view xVal;
                TryExtractAttributeInStartTag(tagView, 0, endLimit, "xmlns:x", xVal);
                rebuilt += " xmlns:x=\"";
                rebuilt.append(xVal.data(), xVal.size());
                rebuilt += "\"";
            }
            for (const auto& kv : extraXmlns) {
                rebuilt += " ";
                rebuilt += kv.first;
                rebuilt += "=\"";
                rebuilt += kv.second;
                rebuilt += "\"";
            }
            rebuilt += ">";
            return rebuilt;
        }
        pos = idx + 1;
    }
}

std::size_t FindNextVmlShape(std::string_view vmlText, std::size_t searchFrom) noexcept
{
    std::size_t pos = searchFrom;
    while (true) {
        const std::size_t idx = vmlText.find("<v:shape", pos);
        if (idx == std::string_view::npos) {
            return std::string_view::npos;
        }

        const std::size_t afterTag = idx + 8;  // length of "<v:shape"
        if (afterTag >= vmlText.size()) {
            return std::string_view::npos;
        }

        const char next = vmlText[afterTag];
        if (next == ' ' || next == '>' || next == '\r' || next == '\n' || next == '\t') {
            return idx;
        }

        pos = idx + 1;
    }
}

std::vector<std::string> ExtractVmlShapes(std::string_view vmlText)
{
    std::vector<std::string> shapes;
    constexpr std::string_view closeTag = "</v:shape>";
    std::size_t searchStart = 0;

    while (true) {
        const std::size_t shapeStart = FindNextVmlShape(vmlText, searchStart);
        if (shapeStart == std::string_view::npos) {
            break;
        }

        const std::size_t shapeEnd = vmlText.find(closeTag, shapeStart);
        if (shapeEnd == std::string_view::npos) {
            break;
        }

        const std::size_t endPos = shapeEnd + closeTag.size();
        shapes.emplace_back(vmlText.substr(shapeStart, endPos - shapeStart));
        searchStart = endPos;
    }

    return shapes;
}

bool IsNoteClientData(std::string_view shapeText) noexcept
{
    const std::size_t clientStart = shapeText.find("<x:ClientData");
    if (clientStart == std::string_view::npos) {
        return false;
    }
    const std::size_t clientTagEnd = FindStartTagEnd(shapeText, clientStart);
    if (clientTagEnd == std::string_view::npos) {
        return false;
    }
    std::string_view objectType;
    if (!TryExtractAttributeInStartTag(shapeText, clientStart, clientTagEnd, "ObjectType", objectType)) {
        return false;
    }
    return EqualsIgnoreCaseAscii(TrimAscii(objectType), "Note");
}

int ExtractTagInt(std::string_view text, std::string_view tagName) noexcept
{
    const std::string openTag = "<" + std::string(tagName) + ">";
    const std::string closeTag = "</" + std::string(tagName) + ">";
    const std::size_t start = text.find(openTag);
    if (start == std::string_view::npos) {
        return -1;
    }

    const std::size_t valueStart = start + openTag.size();
    const std::size_t end = text.find(closeTag, valueStart);
    if (end == std::string_view::npos) {
        return -1;
    }

    int result = -1;
    if (Core::InvariantNumber::TryParseInt(text.substr(valueStart, end - valueStart), result)) {
        return result;
    }
    return -1;
}

void ParseShapeStyleProperties(
    std::string_view styleAttr,
    bool& outIsVisible,
    int& outWidthPx,
    int& outHeightPx) noexcept
{
    outIsVisible = false;
    outWidthPx = 0;
    outHeightPx = 0;

    std::size_t pos = 0;
    while (pos <= styleAttr.size()) {
        std::size_t semi = styleAttr.find(';', pos);
        if (semi == std::string_view::npos) {
            semi = styleAttr.size();
        }
        const std::string_view decl = TrimAscii(styleAttr.substr(pos, semi - pos));
        const std::size_t colon = decl.find(':');
        if (colon != std::string_view::npos) {
            const std::string_view key = TrimAscii(decl.substr(0, colon));
            std::string_view val = TrimAscii(decl.substr(colon + 1));

            if (EqualsIgnoreCaseAscii(key, "visibility")) {
                if (EqualsIgnoreCaseAscii(val, "visible")) {
                    outIsVisible = true;
                }
            } else if (EqualsIgnoreCaseAscii(key, "width") || EqualsIgnoreCaseAscii(key, "height")) {
                if (val.size() >= 2 &&
                    EqualsIgnoreCaseAscii(val.substr(val.size() - 2), "pt")) {
                    val.remove_suffix(2);
                    val = TrimAscii(val);
                }
                double pt = 0.0;
                if (Core::InvariantNumber::TryParseDouble(val, pt) && pt > 0.0) {
                    const int px = RoundHalfToEvenClamped(pt / 0.75);
                    if (EqualsIgnoreCaseAscii(key, "width")) {
                        outWidthPx = px;
                    } else {
                        outHeightPx = px;
                    }
                }
            }
        }
        if (semi == styleAttr.size()) {
            break;
        }
        pos = semi + 1;
    }
}

void LoadCommentsXml(
    Core::WorksheetModel& worksheetModel,
    const ZipArchiveEntry& entry,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName)
{
    XmlDocument document;
    try {
        document = XlsxWorkbookArchiveHelpers::LoadDocument(entry);
    } catch (...) {
        return;
    }

    const auto& root = document.GetRoot();
    if (root.IsNull()) {
        return;
    }

    std::vector<std::string> authors;
    const auto authorsElement = root.GetElement(MainNs + "authors");
    if (!authorsElement.IsNull()) {
        const auto authorElements = authorsElement.GetElements(MainNs + "author");
        authors.reserve(authorElements.size());
        for (const auto& authorElement : authorElements) {
            authors.push_back(authorElement.GetValue());
        }
    }

    const auto commentListElement = root.GetElement(MainNs + "commentList");
    if (commentListElement.IsNull()) {
        return;
    }

    const auto commentElements = commentListElement.GetElements(MainNs + "comment");
    for (const auto& commentElement : commentElements) {
        const auto cellRefAttr = commentElement.GetAttribute("ref");
        if (cellRefAttr.IsNull() || IsNullOrWhiteSpace(cellRefAttr.GetValue())) {
            LoadIssue issue(
                "COM-R001",
                DiagnosticSeverity::Recoverable,
                "A comment with a missing ref attribute was skipped.",
                false);
            issue.SetSheetName(sheetName);
            XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
            continue;
        }

        const std::string& cellRef = cellRefAttr.GetValue();
        Core::CellAddress address;
        if (!XlsxWorkbookSerializerCommon::TryParseCellReference(cellRef, address)) {
            LoadIssue issue(
                "COM-R001",
                DiagnosticSeverity::Recoverable,
                "A comment with invalid ref '" + cellRef + "' was skipped.",
                false);
            issue.SetSheetName(sheetName);
            issue.SetCellRef(cellRef);
            XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
            continue;
        }

        std::string author;
        const auto authorIdAttr = commentElement.GetAttribute("authorId");
        if (!authorIdAttr.IsNull() && !authorIdAttr.GetValue().empty()) {
            int authorId = -1;
            if (Core::InvariantNumber::TryParseInt(authorIdAttr.GetValue(), authorId) &&
                authorId >= 0 &&
                authorId < static_cast<int>(authors.size())) {
                author = authors[static_cast<std::size_t>(authorId)];
            }
        }

        const auto textElement = commentElement.GetElement(MainNs + "text");
        const std::string note = XlsxWorkbookArchiveHelpers::ReadInlineString(textElement);

        auto model = std::make_shared<Core::CommentModel>();
        model->SetRow(address.GetRowIndex());
        model->SetColumn(address.GetColumnIndex());
        model->SetOriginalRow(address.GetRowIndex());
        model->SetOriginalColumn(address.GetColumnIndex());
        model->SetAuthor(std::move(author));
        model->SetNote(note);
        worksheetModel.GetComments().push_back(std::move(model));
    }
}

void LoadVmlDrawing(Core::WorksheetModel& worksheetModel, const ZipArchiveEntry& entry)
{
    std::string vmlText;
    try {
        // Strips optional UTF-8 BOM automatically.
        vmlText = XlsxWorkbookArchiveHelpers::ReadEntryTextUtf8(entry);
    } catch (...) {
        return;
    }

    worksheetModel.SetRawVmlRootStartTag(ExtractPreservedVmlRootStartTag(vmlText));

    std::unordered_map<std::int64_t, std::shared_ptr<Core::CommentModel>> commentMap;
    commentMap.reserve(worksheetModel.GetComments().size());
    for (const auto& comment : worksheetModel.GetComments()) {
        if (!comment) {
            continue;
        }
        const std::int64_t key = MakeCellKey(comment->GetRow(), comment->GetColumn());
        if (commentMap.find(key) == commentMap.end()) {
            commentMap.emplace(key, comment);
        }
    }

    const auto shapes = ExtractVmlShapes(vmlText);
    for (const auto& shapeText : shapes) {
        if (!IsNoteClientData(shapeText)) {
            continue;
        }

        const int row = ExtractTagInt(shapeText, "x:Row");
        const int col = ExtractTagInt(shapeText, "x:Column");
        if (row < 0 || col < 0) {
            continue;
        }

        const auto it = commentMap.find(MakeCellKey(row, col));
        if (it == commentMap.end()) {
            continue;
        }

        auto& model = *it->second;

        // Parse style attribute from the <v:shape ...> opening tag only (supports '...' and "...").
        const std::size_t openTagEnd = FindStartTagEnd(shapeText, 0);
        std::string_view styleAttr;
        if (openTagEnd != std::string::npos &&
            TryExtractAttributeInStartTag(shapeText, 0, openTagEnd, "style", styleAttr)) {
            bool isVisible = false;
            int widthPx = 0;
            int heightPx = 0;
            ParseShapeStyleProperties(styleAttr, isVisible, widthPx, heightPx);

            model.SetIsVisible(isVisible);
            if (widthPx > 0) {
                model.SetWidth(widthPx);
            }
            if (heightPx > 0) {
                model.SetHeight(heightPx);
            }
        }

        model.SetOriginalIsVisible(model.GetIsVisible());
        model.SetOriginalWidth(model.GetWidth());
        model.SetOriginalHeight(model.GetHeight());
        model.SetOriginalRow(model.GetRow());
        model.SetOriginalColumn(model.GetColumn());
        model.SetRawVmlShapeXml(shapeText);
    }
}

}  // namespace

void XlsxWorkbookCommentsLoader::LoadComments(
    Core::WorksheetModel& worksheetModel,
    const ZipArchive& archive,
    std::string_view worksheetUri,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName)
{
    worksheetModel.GetComments().clear();
    worksheetModel.SetRawVmlRootStartTag({});

    const std::string relsUri = GetWorksheetRelsUri(worksheetUri);
    const auto relsEntry = XlsxWorkbookArchiveHelpers::GetEntry(archive, relsUri);
    if (relsEntry.IsNull()) {
        return;
    }

    std::vector<PackageRelationship> rels;
    try {
        rels = XlsxWorkbookArchiveHelpers::LoadPackageRelationships(
            archive, relsUri, worksheetUri);
    } catch (...) {
        return;
    }

    std::string commentsTarget;
    std::string vmlTarget;
    for (const auto& rel : rels) {
        if (rel.type.empty() || rel.resolvedPartUri.empty()) {
            continue;
        }
        if (XlsxWorkbookArchiveHelpers::RelationshipPointsTo(
                rel.type, XlsxWorkbookComments::CommentsRelationshipType)) {
            commentsTarget = rel.resolvedPartUri;
        } else if (XlsxWorkbookArchiveHelpers::RelationshipPointsTo(
                       rel.type, XlsxWorkbookComments::VmlDrawingRelationshipType)) {
            vmlTarget = rel.resolvedPartUri;
        }
    }

    if (commentsTarget.empty()) {
        if (!vmlTarget.empty()) {
            LoadIssue issue(
                "COM-R003",
                DiagnosticSeverity::Recoverable,
                "A VML drawing part was found without a comments relationship; comments were skipped.",
                false);
            issue.SetSheetName(sheetName);
            XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
        }
        return;
    }

    const auto commentsEntry = XlsxWorkbookArchiveHelpers::GetEntry(archive, commentsTarget);
    if (commentsEntry.IsNull()) {
        LoadIssue issue(
            "COM-R002",
            DiagnosticSeverity::Recoverable,
            "Comments part '" + commentsTarget + "' was referenced but not found.",
            false);
        issue.SetSheetName(sheetName);
        XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
        return;
    }

    LoadCommentsXml(worksheetModel, commentsEntry, diagnostics, options, sheetName);

    if (vmlTarget.empty()) {
        LoadIssue issue(
            "COM-R002",
            DiagnosticSeverity::Recoverable,
            "Comments were loaded but the VML drawing part is missing; default shape dimensions will be used.",
            true);
        issue.SetSheetName(sheetName);
        XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
        return;
    }

    const auto vmlEntry = XlsxWorkbookArchiveHelpers::GetEntry(archive, vmlTarget);
    if (vmlEntry.IsNull()) {
        LoadIssue issue(
            "COM-R002",
            DiagnosticSeverity::Recoverable,
            "VML drawing part '" + vmlTarget + "' was referenced but not found; default shape dimensions will be used.",
            true);
        issue.SetSheetName(sheetName);
        XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
        return;
    }

    LoadVmlDrawing(worksheetModel, vmlEntry);
}

}}  // namespace Aspose::Cells_FOSS
