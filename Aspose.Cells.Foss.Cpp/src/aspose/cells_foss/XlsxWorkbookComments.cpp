#include "XlsxWorkbookComments.h"

#include "aspose/cells_foss/XmlElement.h"
#include "aspose/cells_foss/XlsxWorkbookSerializerCommon.h"
#include "aspose/cells_foss/core/CellAddress.h"
#include "aspose/cells_foss/core/InvariantNumber.h"

#include <algorithm>
#include <cctype>
#include <memory>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

namespace {

using Attrs = std::vector<std::pair<std::string, std::string>>;
using Children = std::vector<XmlElement>;

const XNamespace& MainNs = XlsxWorkbookSerializerCommon::MainNs;

XmlElement MakeTextNode(std::string text)
{
    auto node = std::make_shared<XmlNodeData>();
    node->isTextNode = true;
    node->text = std::move(text);
    return XmlElement::MakeElement(std::move(node));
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

/// Finds the index of the closing '>' of an XML start tag starting at startPos,
/// skipping over single- and double-quoted attribute values.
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

struct TagAttrSpan {
    std::size_t valueStart = 0;
    std::size_t valueEnd = 0;
    char quoteChar = '"';
    bool found = false;
};

/// Finds an attribute by name inside an XML start tag slice [0, tagEnd] (tagEnd points to '>').
TagAttrSpan FindAttributeInStartTag(
    std::string_view xml,
    std::size_t tagStart,
    std::size_t tagEnd,
    std::string_view targetAttrName) noexcept
{
    TagAttrSpan result;
    if (tagEnd == std::string_view::npos || tagEnd >= xml.size() || tagStart >= tagEnd) {
        return result;
    }

    // Advance past '<tagName'.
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
        ++pos;  // skip '='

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
            result.valueStart = valStart;
            result.valueEnd = valEnd;
            result.quoteChar = quote;
            result.found = true;
            return result;
        }

        pos = valEnd + 1;
    }

    return result;
}

/// Replaces text inside <tagName>...</tagName> within [rangeStart, rangeEnd).
std::string ReplaceTagContentInRange(
    const std::string& raw,
    std::size_t rangeStart,
    std::size_t rangeEnd,
    std::string_view tagName,
    std::string_view newContent)
{
    const std::string openTag = "<" + std::string(tagName) + ">";
    const std::string closeTag = "</" + std::string(tagName) + ">";

    const std::size_t start = raw.find(openTag, rangeStart);
    if (start == std::string::npos || start >= rangeEnd) {
        return raw;
    }

    const std::size_t contentStart = start + openTag.size();
    const std::size_t end = raw.find(closeTag, contentStart);
    if (end == std::string::npos || end > rangeEnd) {
        return raw;
    }

    std::string updated;
    updated.reserve(raw.size() - (end - contentStart) + newContent.size());
    updated.append(raw, 0, contentStart);
    updated.append(newContent.data(), newContent.size());
    updated.append(raw, end, std::string::npos);
    return updated;
}

/// Updates CSS style properties (width, height, visibility) within a style value string.
std::string PatchCssStyleValue(
    std::string_view styleValue,
    bool updateWidth,
    const std::string& widthPt,
    bool updateHeight,
    const std::string& heightPt,
    bool updateVisibility,
    bool isVisible)
{
    std::vector<std::string> declarations;
    bool widthHandled = !updateWidth;
    bool heightHandled = !updateHeight;
    bool visibilityHandled = !updateVisibility;

    std::size_t pos = 0;
    while (pos <= styleValue.size()) {
        std::size_t semi = styleValue.find(';', pos);
        if (semi == std::string_view::npos) {
            semi = styleValue.size();
        }
        const std::string_view token = styleValue.substr(pos, semi - pos);
        const std::string_view trimmed = TrimAscii(token);
        if (!trimmed.empty()) {
            const std::size_t colon = trimmed.find(':');
            if (colon != std::string_view::npos) {
                const std::string_view propName = TrimAscii(trimmed.substr(0, colon));
                if (updateWidth && EqualsIgnoreCaseAscii(propName, "width")) {
                    declarations.push_back("width:" + widthPt + "pt");
                    widthHandled = true;
                } else if (updateHeight && EqualsIgnoreCaseAscii(propName, "height")) {
                    declarations.push_back("height:" + heightPt + "pt");
                    heightHandled = true;
                } else if (updateVisibility && EqualsIgnoreCaseAscii(propName, "visibility")) {
                    declarations.push_back(isVisible ? "visibility:visible" : "visibility:hidden");
                    visibilityHandled = true;
                } else {
                    declarations.emplace_back(token);
                }
            } else {
                declarations.emplace_back(token);
            }
        }
        if (semi == styleValue.size()) {
            break;
        }
        pos = semi + 1;
    }

    if (!widthHandled) {
        declarations.push_back("width:" + widthPt + "pt");
    }
    if (!heightHandled) {
        declarations.push_back("height:" + heightPt + "pt");
    }
    if (!visibilityHandled) {
        declarations.push_back(isVisible ? "visibility:visible" : "visibility:hidden");
    }

    std::string rebuilt;
    for (std::size_t i = 0; i < declarations.size(); ++i) {
        if (i > 0) {
            rebuilt.push_back(';');
        }
        rebuilt.append(declarations[i]);
    }
    return rebuilt;
}

std::string SetClientDataVisible(const std::string& raw, bool isVisible)
{
    const std::size_t clientStart = raw.find("<x:ClientData");
    const std::size_t clientEnd = raw.find("</x:ClientData>");
    if (clientStart == std::string::npos || clientEnd == std::string::npos || clientEnd <= clientStart) {
        return raw;
    }

    std::string result = raw;

    // Remove any existing <x:Visible/> or <x:Visible ...>...</x:Visible> inside ClientData.
    const std::size_t visPos = result.find("<x:Visible", clientStart);
    const bool hasVisible = (visPos != std::string::npos && visPos < clientEnd);

    if (isVisible) {
        if (!hasVisible) {
            result.insert(clientEnd, "<x:Visible/>");
        }
        return result;
    }

    if (!hasVisible) {
        return result;
    }

    // Remove all <x:Visible...> tags inside <x:ClientData>...</x:ClientData>.
    std::size_t searchPos = clientStart;
    while (true) {
        const std::size_t endLimit = result.find("</x:ClientData>", searchPos);
        if (endLimit == std::string::npos) {
            break;
        }
        const std::size_t tagPos = result.find("<x:Visible", searchPos);
        if (tagPos == std::string::npos || tagPos >= endLimit) {
            break;
        }
        const std::size_t afterName = tagPos + 10;  // length of "<x:Visible"
        if (afterName >= result.size() ||
            (result[afterName] != '/' && result[afterName] != '>' &&
             !std::isspace(static_cast<unsigned char>(result[afterName])))) {
            searchPos = afterName;
            continue;
        }

        const std::size_t closeBracket = result.find('>', tagPos);
        if (closeBracket == std::string::npos || closeBracket >= endLimit) {
            break;
        }

        if (closeBracket > tagPos && result[closeBracket - 1] == '/') {
            result.erase(tagPos, closeBracket - tagPos + 1);
        } else {
            const std::size_t closeTag = result.find("</x:Visible>", closeBracket + 1);
            if (closeTag != std::string::npos && closeTag < endLimit) {
                result.erase(tagPos, (closeTag + 12) - tagPos);
            } else {
                result.erase(tagPos, closeBracket - tagPos + 1);
            }
        }
    }

    return result;
}

std::string BuildDefaultVmlShape(const Core::CommentModel& comment, int shapeId)
{
    const std::string widthPt = XlsxWorkbookComments::FormatPt(comment.GetWidth());
    const std::string heightPt = XlsxWorkbookComments::FormatPt(comment.GetHeight());
    const std::string visStyle = comment.GetIsVisible() ? ";visibility:visible" : ";visibility:hidden";

    const int anchorLeft = comment.GetColumn() + 1;
    const int anchorTop = comment.GetRow() > 0 ? comment.GetRow() - 1 : 0;
    const int anchorRight = comment.GetColumn() + 4;
    const int anchorBottom = comment.GetRow() + 5;

    std::string sb;
    sb.reserve(640);
    sb += "<v:shape id=\"_x0000_s";
    sb += std::to_string(shapeId);
    sb += "\" type=\"#_x0000_t202\"";
    sb += " style=\"position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:";
    sb += widthPt;
    sb += "pt;height:";
    sb += heightPt;
    sb += "pt;z-index:1";
    sb += visStyle;
    sb += "\" fillcolor=\"#ffffe1\" o:insetmode=\"auto\">";
    sb += "<v:fill color2=\"#ffffe1\"/>";
    sb += "<v:shadow on=\"t\" color=\"black\" obscured=\"t\"/>";
    sb += "<v:path o:connecttype=\"none\"/>";
    sb += "<v:textbox style=\"mso-direction-alt:auto\">";
    sb += "<div style=\"text-align:left\"/>";
    sb += "</v:textbox>";
    sb += "<x:ClientData ObjectType=\"Note\">";
    sb += "<x:MoveWithCells/>";
    sb += "<x:SizeWithCells/>";
    sb += "<x:Anchor>";
    sb += std::to_string(anchorLeft);
    sb += ",15,";
    sb += std::to_string(anchorTop);
    sb += ",2,";
    sb += std::to_string(anchorRight);
    sb += ",15,";
    sb += std::to_string(anchorBottom);
    sb += ",16</x:Anchor>";
    sb += "<x:AutoFill>False</x:AutoFill>";
    sb += "<x:Row>";
    sb += std::to_string(comment.GetRow());
    sb += "</x:Row>";
    sb += "<x:Column>";
    sb += std::to_string(comment.GetColumn());
    sb += "</x:Column>";
    if (comment.GetIsVisible()) {
        sb += "<x:Visible/>";
    }
    sb += "</x:ClientData>";
    sb += "</v:shape>";
    return sb;
}

bool HasValidVmlShapeStructure(std::string_view raw) noexcept
{
    if (raw.size() < 20) {
        return false;
    }
    if (raw.compare(0, 8, "<v:shape") != 0) {
        return false;
    }
    const char afterName = raw[8];
    if (afterName != ' ' && afterName != '>' && afterName != '\r' && afterName != '\n' && afterName != '\t') {
        return false;
    }

    const std::size_t openTagEnd = FindStartTagEnd(raw, 0);
    if (openTagEnd == std::string_view::npos) {
        return false;
    }

    const std::size_t clientStart = raw.find("<x:ClientData", openTagEnd + 1);
    if (clientStart == std::string_view::npos) {
        return false;
    }
    const std::size_t clientEnd = raw.find("</x:ClientData>", clientStart + 13);
    if (clientEnd == std::string_view::npos) {
        return false;
    }
    const std::size_t shapeEnd = raw.find("</v:shape>", clientEnd + 15);
    if (shapeEnd == std::string_view::npos) {
        return false;
    }

    return true;
}

std::string PatchVmlShape(
    const std::string& rawInput,
    const Core::CommentModel& comment,
    int shapeId)
{
    if (!HasValidVmlShapeStructure(rawInput)) {
        return BuildDefaultVmlShape(comment, shapeId);
    }

    std::string raw = rawInput;

    // 1. Update shape id inside the <v:shape ...> opening tag (supports both '...' and "...").
    {
        const std::size_t openTagEnd = FindStartTagEnd(raw, 0);
        const TagAttrSpan idSpan = FindAttributeInStartTag(raw, 0, openTagEnd, "id");
        if (idSpan.found) {
            const std::string newId = "_x0000_s" + std::to_string(shapeId);
            const std::string_view currentId(
                raw.data() + idSpan.valueStart, idSpan.valueEnd - idSpan.valueStart);
            if (currentId != newId && currentId.compare(0, 8, "_x0000_s") == 0) {
                raw.replace(idSpan.valueStart, idSpan.valueEnd - idSpan.valueStart, newId);
            }
        }
    }

    bool missingHiddenVisibility = false;
    if (!comment.GetIsVisible()) {
        const std::size_t openTagEnd = FindStartTagEnd(raw, 0);
        const TagAttrSpan styleSpan = FindAttributeInStartTag(raw, 0, openTagEnd, "style");
        if (!styleSpan.found) {
            missingHiddenVisibility = true;
        } else {
            const std::string_view sv(raw.data() + styleSpan.valueStart, styleSpan.valueEnd - styleSpan.valueStart);
            std::string lowerSv;
            lowerSv.reserve(sv.size());
            for (char c : sv) {
                lowerSv.push_back(static_cast<char>(std::tolower(static_cast<unsigned char>(c))));
            }
            if (lowerSv.find("visibility") == std::string::npos) {
                missingHiddenVisibility = true;
            }
        }
    }

    const bool widthChanged = comment.GetWidth() != comment.GetOriginalWidth();
    const bool heightChanged = comment.GetHeight() != comment.GetOriginalHeight();
    const bool visibilityChanged = (comment.GetIsVisible() != comment.GetOriginalIsVisible()) || missingHiddenVisibility;
    const bool rowChanged = comment.GetRow() != comment.GetOriginalRow();
    const bool columnChanged = comment.GetColumn() != comment.GetOriginalColumn();

    // If none of the tracked comment fields changed, preserve original VML attributes verbatim.
    if (!widthChanged && !heightChanged && !visibilityChanged && !rowChanged && !columnChanged) {
        return raw;
    }

    // 2. Patch style attribute within the <v:shape ...> opening tag only (supports '...' and "...").
    if (widthChanged || heightChanged || visibilityChanged) {
        const std::size_t openTagEnd = FindStartTagEnd(raw, 0);
        const TagAttrSpan styleSpan = FindAttributeInStartTag(raw, 0, openTagEnd, "style");
        const std::string widthPt = XlsxWorkbookComments::FormatPt(comment.GetWidth());
        const std::string heightPt = XlsxWorkbookComments::FormatPt(comment.GetHeight());

        if (styleSpan.found) {
            const std::string_view currentStyle(
                raw.data() + styleSpan.valueStart, styleSpan.valueEnd - styleSpan.valueStart);
            const std::string patchedStyle = PatchCssStyleValue(
                currentStyle,
                widthChanged, widthPt,
                heightChanged, heightPt,
                visibilityChanged, comment.GetIsVisible());
            raw.replace(styleSpan.valueStart, styleSpan.valueEnd - styleSpan.valueStart, patchedStyle);
        } else if (openTagEnd != std::string::npos) {
            std::string insertedStyle = " style=\"position:absolute;width:" + widthPt +
                                        "pt;height:" + heightPt + "pt" +
                                        (comment.GetIsVisible() ? ";visibility:visible\"" : ";visibility:hidden\"");
            raw.insert(openTagEnd, insertedStyle);
        }
    }

    // 3. Patch <x:Row>, <x:Column>, and <x:Visible/> inside <x:ClientData>.
    if (rowChanged || columnChanged) {
        const std::size_t clientStart = raw.find("<x:ClientData");
        const std::size_t clientEnd = raw.find("</x:ClientData>");
        if (clientStart != std::string::npos && clientEnd != std::string::npos && clientEnd > clientStart) {
            if (rowChanged) {
                raw = ReplaceTagContentInRange(
                    raw, clientStart, clientEnd, "x:Row", std::to_string(comment.GetRow()));
            }
            const std::size_t updatedClientStart = raw.find("<x:ClientData");
            const std::size_t updatedClientEnd = raw.find("</x:ClientData>");
            if (columnChanged && updatedClientStart != std::string::npos &&
                updatedClientEnd != std::string::npos && updatedClientEnd > updatedClientStart) {
                raw = ReplaceTagContentInRange(
                    raw, updatedClientStart, updatedClientEnd, "x:Column",
                    std::to_string(comment.GetColumn()));
            }
        }
    }

    if (visibilityChanged) {
        raw = SetClientDataVisible(raw, comment.GetIsVisible());
    }

    return raw;
}

std::string BuildVmlContent(const Core::WorksheetModel& worksheet)
{
    std::string sb;
    sb.reserve(1024);

    if (!worksheet.GetRawVmlRootStartTag().empty()) {
        sb += worksheet.GetRawVmlRootStartTag();
    } else {
        sb += "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\"";
        sb += " xmlns:o=\"urn:schemas-microsoft-com:office:office\"";
        sb += " xmlns:x=\"urn:schemas-microsoft-com:office:excel\">";
    }

    sb += "<o:shapelayout v:ext=\"edit\">";
    sb += "<o:idmap v:ext=\"edit\" data=\"1\"/>";
    sb += "</o:shapelayout>";
    sb += "<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\"";
    sb += " path=\"m,l,21600r21600,l21600,xe\">";
    sb += "<v:stroke joinstyle=\"miter\"/>";
    sb += "<v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/>";
    sb += "</v:shapetype>";

    const auto sorted = XlsxWorkbookComments::SortComments(worksheet.GetComments());
    for (std::size_t i = 0; i < sorted.size(); ++i) {
        const auto& comment = *sorted[i];
        const int shapeId = 1025 + static_cast<int>(i);
        if (comment.GetRawVmlShapeXml().has_value()) {
            sb += PatchVmlShape(*comment.GetRawVmlShapeXml(), comment, shapeId);
        } else {
            sb += BuildDefaultVmlShape(comment, shapeId);
        }
    }

    sb += "</xml>";
    return sb;
}

}  // namespace

XmlDocument XlsxWorkbookComments::BuildCommentsDocument(const Core::WorksheetModel& worksheet)
{
    const auto sorted = SortComments(worksheet.GetComments());

    std::vector<std::string> authors;
    std::unordered_map<std::string, int> authorToIndex;
    for (const auto& comment : sorted) {
        const std::string& author = comment->GetAuthor();
        if (authorToIndex.find(author) == authorToIndex.end()) {
            authorToIndex[author] = static_cast<int>(authors.size());
            authors.push_back(author);
        }
    }

    auto authorsElement = XmlElement::MakeElement(MainNs + "authors");
    for (const auto& author : authors) {
        auto authorElem = XmlElement::MakeElement(MainNs + "author");
        if (!author.empty()) {
            authorElem.AddChild(MakeTextNode(author));
        }
        authorsElement.AddChild(std::move(authorElem));
    }

    auto commentListElement = XmlElement::MakeElement(MainNs + "commentList");
    for (const auto& comment : sorted) {
        const auto it = authorToIndex.find(comment->GetAuthor());
        const int authorId = (it != authorToIndex.end()) ? it->second : 0;
        const std::string cellRef =
            Core::CellAddress(comment->GetRow(), comment->GetColumn()).ToString();

        auto tElement = XlsxWorkbookSerializerCommon::CreateTextElement(comment->GetNote());
        auto runElement = XmlElement::MakeElement(
            MainNs + "r", Attrs{}, Children{std::move(tElement)});
        auto textElement = XmlElement::MakeElement(
            MainNs + "text", Attrs{}, Children{std::move(runElement)});

        auto commentElement = XmlElement::MakeElement(
            MainNs + "comment",
            Attrs{
                {"ref", cellRef},
                {"authorId", std::to_string(authorId)},
            },
            Children{std::move(textElement)});

        commentListElement.AddChild(std::move(commentElement));
    }

    auto root = XmlElement::MakeElement(
        MainNs + "comments",
        Attrs{},
        Children{std::move(authorsElement), std::move(commentListElement)});
    return XmlDocument::Build(root);
}

void XlsxWorkbookComments::WriteVmlDrawing(
    ZipArchive& archive,
    const Core::WorksheetModel& worksheet,
    std::string_view vmlPartPath)
{
    XlsxWorkbookSerializerCommon::WriteUtf8Entry(
        archive, vmlPartPath, BuildVmlContent(worksheet));
}

std::string XlsxWorkbookComments::FormatPt(int pixels)
{
    return Core::InvariantNumber::FormatDoubleFixedTrimmed(
        static_cast<double>(pixels) * 0.75, 2);
}

std::vector<std::shared_ptr<Core::CommentModel>> XlsxWorkbookComments::SortComments(
    const std::vector<std::shared_ptr<Core::CommentModel>>& comments)
{
    std::vector<std::shared_ptr<Core::CommentModel>> sorted;
    sorted.reserve(comments.size());
    for (const auto& c : comments) {
        if (c) {
            sorted.push_back(c);
        }
    }

    std::sort(sorted.begin(), sorted.end(),
              [](const std::shared_ptr<Core::CommentModel>& left,
                 const std::shared_ptr<Core::CommentModel>& right) {
                  if (left->GetRow() != right->GetRow()) {
                      return left->GetRow() < right->GetRow();
                  }
                  return left->GetColumn() < right->GetColumn();
              });
    return sorted;
}

}}  // namespace Aspose::Cells_FOSS
