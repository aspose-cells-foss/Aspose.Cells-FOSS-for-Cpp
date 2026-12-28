#include "XlsxWorkbookPicturesLoader.h"
#include "XlsxWorkbookPictures.h"

#include "aspose/cells_foss/ChartType.h"
#include "aspose/cells_foss/DiagnosticSeverity.h"
#include "aspose/cells_foss/LoadIssue.h"
#include "aspose/cells_foss/XmlDocument.h"
#include "aspose/cells_foss/XmlElement.h"
#include "aspose/cells_foss/XlsxWorkbookArchiveHelpers.h"
#include "aspose/cells_foss/XlsxWorkbookSerializerCommon.h"
#include "aspose/cells_foss/core/ChartModel.h"
#include "aspose/cells_foss/core/DrawingRelationshipModel.h"
#include "aspose/cells_foss/core/InvariantNumber.h"
#include "aspose/cells_foss/core/PictureModel.h"
#include "aspose/cells_foss/core/ShapeImageModel.h"
#include "aspose/cells_foss/core/ShapeModel.h"

#include <algorithm>
#include <cctype>
#include <cstdint>
#include <memory>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

namespace {

constexpr int kMaxExcelRow = 1048575;
constexpr int kMaxExcelColumn = 16383;
constexpr std::int64_t kDefaultColWidthEmu = 609600LL;
constexpr std::int64_t kDefaultRowHeightEmu = 190500LL;

const XNamespace& XdrNs = XlsxWorkbookPictures::XdrNs;
const XNamespace& ANs = XlsxWorkbookPictures::ANs;
const XNamespace& ChartNs = XlsxWorkbookPictures::ChartNs;
const XNamespace& ChartExNs = XlsxWorkbookPictures::ChartExNs;
const XNamespace& McNs = XlsxWorkbookPictures::McNs;
const XNamespace& RelationshipNs = XlsxWorkbookSerializerCommon::RelationshipNs;
const XNamespace& PackageRelationshipNs = XlsxWorkbookSerializerCommon::PackageRelationshipNs;

struct ChartTarget {
    std::string id;
    std::string uri;
    bool isChartEx = false;
};

struct ImageTarget {
    std::string id;
    std::string uri;
};

bool EqualsIgnoreCase(std::string_view left, std::string_view right) noexcept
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

std::string AsciiToLower(std::string_view input)
{
    std::string out;
    out.reserve(input.size());
    for (char ch : input) {
        out.push_back(static_cast<char>(std::tolower(static_cast<unsigned char>(ch))));
    }
    return out;
}

std::string BuildRelsUri(std::string_view partUri)
{
    while (!partUri.empty() && partUri.front() == '/') {
        partUri.remove_prefix(1);
    }
    const auto slashIndex = partUri.rfind('/');
    const std::string directory = (slashIndex != std::string_view::npos)
        ? std::string(partUri.substr(0, slashIndex + 1))
        : std::string();
    const std::string fileName = (slashIndex != std::string_view::npos)
        ? std::string(partUri.substr(slashIndex + 1))
        : std::string(partUri);
    return "/" + directory + "_rels/" + fileName + ".rels";
}

int ParseAnchorInt(const XmlElement& element) noexcept
{
    if (element.IsNull()) {
        return 0;
    }
    int value = 0;
    if (Core::InvariantNumber::TryParseInt(element.GetValue(), value)) {
        return value;
    }
    return 0;
}

std::int64_t ParseAnchorInt64(const XmlElement& element) noexcept
{
    if (element.IsNull()) {
        return 0;
    }
    std::int64_t value = 0;
    if (Core::InvariantNumber::TryParseInt64(element.GetValue(), value)) {
        return value;
    }
    return 0;
}

std::int64_t ParseInt64Attribute(const XmlAttribute& attr) noexcept
{
    if (attr.IsNull()) {
        return 0;
    }
    std::int64_t value = 0;
    if (Core::InvariantNumber::TryParseInt64(attr.GetValue(), value)) {
        return value;
    }
    return 0;
}

int ComputeClampedLowerRightColumn(int upperLeftCol, std::int64_t cx) noexcept
{
    const int clampedUl = std::clamp(upperLeftCol, 0, kMaxExcelColumn);
    const std::int64_t colSpan = (cx > 0) ? (cx / kDefaultColWidthEmu + 1) : 1;
    const std::int64_t maxSpan = static_cast<std::int64_t>(kMaxExcelColumn - clampedUl);
    const std::int64_t clampedSpan = std::min(colSpan, maxSpan);
    return static_cast<int>(static_cast<std::int64_t>(clampedUl) + clampedSpan);
}

int ComputeClampedLowerRightRow(int upperLeftRow, std::int64_t cy) noexcept
{
    const int clampedUl = std::clamp(upperLeftRow, 0, kMaxExcelRow);
    const std::int64_t rowSpan = (cy > 0) ? (cy / kDefaultRowHeightEmu + 1) : 1;
    const std::int64_t maxSpan = static_cast<std::int64_t>(kMaxExcelRow - clampedUl);
    const std::int64_t clampedSpan = std::min(rowSpan, maxSpan);
    return static_cast<int>(static_cast<std::int64_t>(clampedUl) + clampedSpan);
}

std::string FindDrawingUri(const ZipArchive& archive, std::string_view worksheetUri)
{
    const std::string relsUri = BuildRelsUri(worksheetUri);
    const auto entry = XlsxWorkbookArchiveHelpers::GetEntry(archive, relsUri);
    if (entry.IsNull()) {
        return {};
    }

    const auto doc = XlsxWorkbookArchiveHelpers::LoadDocument(entry);
    if (doc.IsNull() || doc.GetRoot().IsNull()) {
        return {};
    }

    for (const auto& rel : doc.GetRoot().GetElements(PackageRelationshipNs + "Relationship")) {
        const auto typeAttr = rel.GetAttribute("Type");
        const auto targetAttr = rel.GetAttribute("Target");
        if (typeAttr.IsNull() || targetAttr.IsNull() || targetAttr.GetValue().empty()) {
            continue;
        }
        if (EqualsIgnoreCase(typeAttr.GetValue(), XlsxWorkbookPictures::DrawingRelationshipType)) {
            return XlsxWorkbookArchiveHelpers::ResolvePartUri(worksheetUri, targetAttr.GetValue());
        }
    }
    return {};
}

// Preserves .rels order while supporting case-insensitive rId lookup.
struct DrawingImageTargets {
    std::vector<ImageTarget> ordered;
    std::unordered_map<std::string, std::size_t> byLowerId;

    const std::string* FindUri(std::string_view rId) const noexcept
    {
        const auto it = byLowerId.find(AsciiToLower(rId));
        if (it == byLowerId.end()) {
            return nullptr;
        }
        return &ordered[it->second].uri;
    }
};

struct DrawingChartTargets {
    std::vector<ChartTarget> ordered;
    std::unordered_map<std::string, std::size_t> byLowerId;

    const ChartTarget* Find(std::string_view rId) const noexcept
    {
        const auto it = byLowerId.find(AsciiToLower(rId));
        if (it == byLowerId.end()) {
            return nullptr;
        }
        return &ordered[it->second];
    }
};

DrawingImageTargets LoadDrawingImageTargets(const ZipArchive& archive, std::string_view drawingUri)
{
    DrawingImageTargets result;
    const auto entry = XlsxWorkbookArchiveHelpers::GetEntry(archive, BuildRelsUri(drawingUri));
    if (entry.IsNull()) {
        return result;
    }

    const auto doc = XlsxWorkbookArchiveHelpers::LoadDocument(entry);
    if (doc.IsNull() || doc.GetRoot().IsNull()) {
        return result;
    }

    for (const auto& rel : doc.GetRoot().GetElements(PackageRelationshipNs + "Relationship")) {
        const auto idAttr = rel.GetAttribute("Id");
        const auto typeAttr = rel.GetAttribute("Type");
        const auto targetAttr = rel.GetAttribute("Target");
        if (idAttr.IsNull() || typeAttr.IsNull() || targetAttr.IsNull() ||
            idAttr.GetValue().empty() || targetAttr.GetValue().empty()) {
            continue;
        }
        if (!EqualsIgnoreCase(typeAttr.GetValue(), XlsxWorkbookPictures::ImageRelationshipType)) {
            continue;
        }
        const std::string key = AsciiToLower(idAttr.GetValue());
        const std::string resolved =
            XlsxWorkbookArchiveHelpers::ResolvePartUri(drawingUri, targetAttr.GetValue());
        const auto existing = result.byLowerId.find(key);
        if (existing != result.byLowerId.end()) {
            result.ordered[existing->second].uri = resolved;
        } else {
            result.byLowerId.emplace(key, result.ordered.size());
            result.ordered.push_back({idAttr.GetValue(), resolved});
        }
    }

    return result;
}

DrawingChartTargets LoadDrawingChartTargets(const ZipArchive& archive, std::string_view drawingUri)
{
    DrawingChartTargets result;
    const auto entry = XlsxWorkbookArchiveHelpers::GetEntry(archive, BuildRelsUri(drawingUri));
    if (entry.IsNull()) {
        return result;
    }

    const auto doc = XlsxWorkbookArchiveHelpers::LoadDocument(entry);
    if (doc.IsNull() || doc.GetRoot().IsNull()) {
        return result;
    }

    for (const auto& rel : doc.GetRoot().GetElements(PackageRelationshipNs + "Relationship")) {
        const auto idAttr = rel.GetAttribute("Id");
        const auto typeAttr = rel.GetAttribute("Type");
        const auto targetAttr = rel.GetAttribute("Target");
        if (idAttr.IsNull() || typeAttr.IsNull() || targetAttr.IsNull() ||
            idAttr.GetValue().empty() || targetAttr.GetValue().empty()) {
            continue;
        }
        const bool isStandard =
            EqualsIgnoreCase(typeAttr.GetValue(), XlsxWorkbookPictures::ChartRelationshipType);
        const bool isChartEx =
            EqualsIgnoreCase(typeAttr.GetValue(), XlsxWorkbookPictures::ChartExRelationshipType);
        if (!isStandard && !isChartEx) {
            continue;
        }
        const std::string key = AsciiToLower(idAttr.GetValue());
        const std::string resolved =
            XlsxWorkbookArchiveHelpers::ResolvePartUri(drawingUri, targetAttr.GetValue());
        const auto existing = result.byLowerId.find(key);
        if (existing != result.byLowerId.end()) {
            result.ordered[existing->second].uri = resolved;
            result.ordered[existing->second].isChartEx = isChartEx;
        } else {
            result.byLowerId.emplace(key, result.ordered.size());
            result.ordered.push_back({idAttr.GetValue(), resolved, isChartEx});
        }
    }

    return result;
}

// ---------------------------------------------------------------------------
// Picture loading helpers
// ---------------------------------------------------------------------------

std::string GetBlipRId(const XmlElement& pic)
{
    const auto blipFill = pic.GetElement(XdrNs + "blipFill");
    if (blipFill.IsNull()) {
        return {};
    }
    const auto blip = blipFill.GetElement(ANs + "blip");
    if (blip.IsNull()) {
        return {};
    }
    const auto embedAttr = blip.GetAttribute(RelationshipNs + "embed");
    return embedAttr.IsNull() ? std::string() : embedAttr.GetValue();
}

std::string GetPictureName(const XmlElement& pic)
{
    const auto nvPicPr = pic.GetElement(XdrNs + "nvPicPr");
    if (nvPicPr.IsNull()) {
        return {};
    }
    const auto cNvPr = nvPicPr.GetElement(XdrNs + "cNvPr");
    if (cNvPr.IsNull()) {
        return {};
    }
    const auto nameAttr = cNvPr.GetAttribute("name");
    return nameAttr.IsNull() ? std::string() : nameAttr.GetValue();
}

bool LoadImageData(
    const std::string& rId,
    const DrawingImageTargets& imageTargets,
    const ZipArchive& archive,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName,
    const std::string& pictureName,
    std::vector<std::uint8_t>& outData)
{
    const std::string* mediaUri = imageTargets.FindUri(rId);
    if (mediaUri == nullptr) {
        LoadIssue issue(
            "PIC-L001",
            DiagnosticSeverity::LossyRecoverable,
            "Image relationship '" + rId + "' for picture '" + pictureName +
                "' could not be resolved; picture was dropped.",
            true,
            true);
        issue.SetSheetName(sheetName);
        XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
        return false;
    }

    const auto mediaEntry = XlsxWorkbookArchiveHelpers::GetEntry(archive, *mediaUri);
    if (mediaEntry.IsNull()) {
        LoadIssue issue(
            "PIC-L001",
            DiagnosticSeverity::LossyRecoverable,
            "Image media file '" + *mediaUri + "' was not found in the package; picture was dropped.",
            true,
            true);
        issue.SetSheetName(sheetName);
        XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
        return false;
    }

    outData = mediaEntry.Open();
    return true;
}

void LoadSpPrExtents(const XmlElement& element, std::int64_t& outCx, std::int64_t& outCy)
{
    const auto spPr = element.GetElement(XdrNs + "spPr");
    if (spPr.IsNull()) {
        return;
    }
    const auto xfrm = spPr.GetElement(ANs + "xfrm");
    if (xfrm.IsNull()) {
        return;
    }
    const auto ext = xfrm.GetElement(ANs + "ext");
    if (ext.IsNull()) {
        return;
    }
    outCx = ParseInt64Attribute(ext.GetAttribute("cx"));
    outCy = ParseInt64Attribute(ext.GetAttribute("cy"));
}

std::shared_ptr<Core::PictureModel> ParseTwoCellPicture(
    const XmlElement& pic,
    const XmlElement& fromEl,
    const XmlElement& toEl,
    const DrawingImageTargets& imageTargets,
    const ZipArchive& archive,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName)
{
    const std::string rId = GetBlipRId(pic);
    if (rId.empty()) {
        return nullptr;
    }

    const std::string name = GetPictureName(pic);
    std::vector<std::uint8_t> imageData;
    if (!LoadImageData(rId, imageTargets, archive, diagnostics, options, sheetName, name, imageData)) {
        return nullptr;
    }

    auto model = std::make_shared<Core::PictureModel>();
    model->SetName(name);
    model->SetUpperLeftColumn(ParseAnchorInt(fromEl.GetElement(XdrNs + "col")));
    model->SetUpperLeftColumnOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "colOff")));
    model->SetUpperLeftRow(ParseAnchorInt(fromEl.GetElement(XdrNs + "row")));
    model->SetUpperLeftRowOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "rowOff")));
    model->SetLowerRightColumn(ParseAnchorInt(toEl.GetElement(XdrNs + "col")));
    model->SetLowerRightColumnOffset(ParseAnchorInt64(toEl.GetElement(XdrNs + "colOff")));
    model->SetLowerRightRow(ParseAnchorInt(toEl.GetElement(XdrNs + "row")));
    model->SetLowerRightRowOffset(ParseAnchorInt64(toEl.GetElement(XdrNs + "rowOff")));
    model->SetImageExtension(XlsxWorkbookPictures::DetectImageExtension(imageData));
    model->SetImageData(std::move(imageData));
    model->SetOriginalRId(rId);

    std::int64_t cx = 0;
    std::int64_t cy = 0;
    LoadSpPrExtents(pic, cx, cy);
    model->SetExtentCx(cx);
    model->SetExtentCy(cy);
    return model;
}

std::shared_ptr<Core::PictureModel> ParseOneCellPicture(
    const XmlElement& pic,
    const XmlElement& fromEl,
    const XmlElement& extEl,
    const DrawingImageTargets& imageTargets,
    const ZipArchive& archive,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName)
{
    const std::string rId = GetBlipRId(pic);
    if (rId.empty()) {
        return nullptr;
    }

    const std::string name = GetPictureName(pic);
    std::vector<std::uint8_t> imageData;
    if (!LoadImageData(rId, imageTargets, archive, diagnostics, options, sheetName, name, imageData)) {
        return nullptr;
    }

    const int fromCol = std::clamp(ParseAnchorInt(fromEl.GetElement(XdrNs + "col")), 0, kMaxExcelColumn);
    const int fromRow = std::clamp(ParseAnchorInt(fromEl.GetElement(XdrNs + "row")), 0, kMaxExcelRow);
    const std::int64_t cx = extEl.IsNull() ? 0 : ParseInt64Attribute(extEl.GetAttribute("cx"));
    const std::int64_t cy = extEl.IsNull() ? 0 : ParseInt64Attribute(extEl.GetAttribute("cy"));

    auto model = std::make_shared<Core::PictureModel>();
    model->SetName(name);
    model->SetUpperLeftColumn(fromCol);
    model->SetUpperLeftColumnOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "colOff")));
    model->SetUpperLeftRow(fromRow);
    model->SetUpperLeftRowOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "rowOff")));
    model->SetLowerRightColumn(ComputeClampedLowerRightColumn(fromCol, cx));
    model->SetLowerRightRow(ComputeClampedLowerRightRow(fromRow, cy));
    model->SetExtentCx(cx);
    model->SetExtentCy(cy);
    model->SetImageExtension(XlsxWorkbookPictures::DetectImageExtension(imageData));
    model->SetImageData(std::move(imageData));
    model->SetOriginalRId(rId);
    return model;
}

void LoadTwoCellAnchorPictures(
    Core::WorksheetModel& worksheetModel,
    const XmlElement& drawingRoot,
    const DrawingImageTargets& imageTargets,
    const ZipArchive& archive,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName)
{
    for (const auto& anchor : drawingRoot.GetElements(XdrNs + "twoCellAnchor")) {
        const auto pic = anchor.GetElement(XdrNs + "pic");
        if (pic.IsNull()) {
            continue;
        }
        const auto fromEl = anchor.GetElement(XdrNs + "from");
        const auto toEl = anchor.GetElement(XdrNs + "to");
        if (fromEl.IsNull() || toEl.IsNull()) {
            continue;
        }
        auto model = ParseTwoCellPicture(pic, fromEl, toEl, imageTargets, archive, diagnostics, options, sheetName);
        if (model) {
            worksheetModel.GetPictures().push_back(std::move(model));
        }
    }
}

void LoadOneCellAnchorPictures(
    Core::WorksheetModel& worksheetModel,
    const XmlElement& drawingRoot,
    const DrawingImageTargets& imageTargets,
    const ZipArchive& archive,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName)
{
    for (const auto& anchor : drawingRoot.GetElements(XdrNs + "oneCellAnchor")) {
        const auto pic = anchor.GetElement(XdrNs + "pic");
        if (pic.IsNull()) {
            continue;
        }
        const auto fromEl = anchor.GetElement(XdrNs + "from");
        if (fromEl.IsNull()) {
            continue;
        }
        const auto extEl = anchor.GetElement(XdrNs + "ext");
        auto model = ParseOneCellPicture(pic, fromEl, extEl, imageTargets, archive, diagnostics, options, sheetName);
        if (model) {
            worksheetModel.GetPictures().push_back(std::move(model));
        }
    }
}

void LoadShapeImages(
    Core::WorksheetModel& worksheetModel,
    const DrawingImageTargets& imageTargets,
    const ZipArchive& archive)
{
    worksheetModel.GetShapeImages().clear();

    std::unordered_set<std::string> claimedRIds;
    for (const auto& pic : worksheetModel.GetPictures()) {
        if (!pic->GetOriginalRId().empty()) {
            claimedRIds.insert(pic->GetOriginalRId());
        }
    }

    for (const auto& target : imageTargets.ordered) {
        if (claimedRIds.count(target.id) != 0) {
            continue;
        }
        const auto entry = XlsxWorkbookArchiveHelpers::GetEntry(archive, target.uri);
        if (entry.IsNull()) {
            continue;
        }
        const auto& bytes = entry.Open();
        if (bytes.empty()) {
            continue;
        }
        auto shapeImage = std::make_shared<Core::ShapeImageModel>();
        shapeImage->SetOriginalRId(target.id);
        shapeImage->SetExtension(XlsxWorkbookPictures::DetectImageExtension(bytes));
        shapeImage->SetImageData(bytes);
        worksheetModel.GetShapeImages().push_back(std::move(shapeImage));
    }
}

// ---------------------------------------------------------------------------
// Shape loading helpers
// ---------------------------------------------------------------------------

std::string GetNonVisualName(const XmlElement& container, std::string_view nvElementName)
{
    const auto nv = container.GetElement(nvElementName);
    if (nv.IsNull()) {
        return {};
    }
    const auto cNvPr = nv.GetElement(XdrNs + "cNvPr");
    if (cNvPr.IsNull()) {
        return {};
    }
    const auto nameAttr = cNvPr.GetAttribute("name");
    return nameAttr.IsNull() ? std::string() : nameAttr.GetValue();
}

std::string GetGeometryType(const XmlElement& shapeElem)
{
    const auto spPr = shapeElem.GetElement(XdrNs + "spPr");
    if (spPr.IsNull()) {
        return "rect";
    }
    const auto prstGeom = spPr.GetElement(ANs + "prstGeom");
    if (prstGeom.IsNull()) {
        return "rect";
    }
    const auto prstAttr = prstGeom.GetAttribute("prst");
    return prstAttr.IsNull() ? std::string("rect") : prstAttr.GetValue();
}

std::shared_ptr<Core::ShapeModel> ParseTwoCellShape(
    const XmlElement& sp,
    const XmlElement& fromEl,
    const XmlElement& toEl)
{
    auto model = std::make_shared<Core::ShapeModel>();
    model->SetName(GetNonVisualName(sp, XdrNs + "nvSpPr"));
    model->SetUpperLeftColumn(ParseAnchorInt(fromEl.GetElement(XdrNs + "col")));
    model->SetUpperLeftColumnOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "colOff")));
    model->SetUpperLeftRow(ParseAnchorInt(fromEl.GetElement(XdrNs + "row")));
    model->SetUpperLeftRowOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "rowOff")));
    model->SetLowerRightColumn(ParseAnchorInt(toEl.GetElement(XdrNs + "col")));
    model->SetLowerRightColumnOffset(ParseAnchorInt64(toEl.GetElement(XdrNs + "colOff")));
    model->SetLowerRightRow(ParseAnchorInt(toEl.GetElement(XdrNs + "row")));
    model->SetLowerRightRowOffset(ParseAnchorInt64(toEl.GetElement(XdrNs + "rowOff")));
    model->SetGeometryType(GetGeometryType(sp));

    const auto styleEl = sp.GetElement(XdrNs + "style");
    if (!styleEl.IsNull()) {
        model->SetRawStyleXml(styleEl.ToXmlString());
    }
    const auto txBodyEl = sp.GetElement(XdrNs + "txBody");
    if (!txBodyEl.IsNull()) {
        model->SetRawTxBodyXml(txBodyEl.ToXmlString());
    }
    model->SetRawElementXml(sp.ToXmlString());

    std::int64_t cx = 0;
    std::int64_t cy = 0;
    LoadSpPrExtents(sp, cx, cy);
    model->SetExtentCx(cx);
    model->SetExtentCy(cy);
    return model;
}

std::shared_ptr<Core::ShapeModel> ParseOneCellShape(
    const XmlElement& sp,
    const XmlElement& fromEl,
    const XmlElement& extEl)
{
    const int fromCol = std::clamp(ParseAnchorInt(fromEl.GetElement(XdrNs + "col")), 0, kMaxExcelColumn);
    const int fromRow = std::clamp(ParseAnchorInt(fromEl.GetElement(XdrNs + "row")), 0, kMaxExcelRow);
    const std::int64_t cx = extEl.IsNull() ? 0 : ParseInt64Attribute(extEl.GetAttribute("cx"));
    const std::int64_t cy = extEl.IsNull() ? 0 : ParseInt64Attribute(extEl.GetAttribute("cy"));

    auto model = std::make_shared<Core::ShapeModel>();
    model->SetName(GetNonVisualName(sp, XdrNs + "nvSpPr"));
    model->SetUpperLeftColumn(fromCol);
    model->SetUpperLeftColumnOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "colOff")));
    model->SetUpperLeftRow(fromRow);
    model->SetUpperLeftRowOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "rowOff")));
    model->SetLowerRightColumn(ComputeClampedLowerRightColumn(fromCol, cx));
    model->SetLowerRightRow(ComputeClampedLowerRightRow(fromRow, cy));
    model->SetExtentCx(cx);
    model->SetExtentCy(cy);
    model->SetGeometryType(GetGeometryType(sp));

    const auto styleEl = sp.GetElement(XdrNs + "style");
    if (!styleEl.IsNull()) {
        model->SetRawStyleXml(styleEl.ToXmlString());
    }
    const auto txBodyEl = sp.GetElement(XdrNs + "txBody");
    if (!txBodyEl.IsNull()) {
        model->SetRawTxBodyXml(txBodyEl.ToXmlString());
    }
    model->SetRawElementXml(sp.ToXmlString());
    return model;
}

std::shared_ptr<Core::ShapeModel> ParseTwoCellConnector(
    const XmlElement& cxnSp,
    const XmlElement& fromEl,
    const XmlElement& toEl)
{
    auto model = std::make_shared<Core::ShapeModel>();
    model->SetName(GetNonVisualName(cxnSp, XdrNs + "nvCxnSpPr"));
    model->SetUpperLeftColumn(ParseAnchorInt(fromEl.GetElement(XdrNs + "col")));
    model->SetUpperLeftColumnOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "colOff")));
    model->SetUpperLeftRow(ParseAnchorInt(fromEl.GetElement(XdrNs + "row")));
    model->SetUpperLeftRowOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "rowOff")));
    model->SetLowerRightColumn(ParseAnchorInt(toEl.GetElement(XdrNs + "col")));
    model->SetLowerRightColumnOffset(ParseAnchorInt64(toEl.GetElement(XdrNs + "colOff")));
    model->SetLowerRightRow(ParseAnchorInt(toEl.GetElement(XdrNs + "row")));
    model->SetLowerRightRowOffset(ParseAnchorInt64(toEl.GetElement(XdrNs + "rowOff")));
    model->SetGeometryType(GetGeometryType(cxnSp));
    model->SetRawElementXml(cxnSp.ToXmlString());
    return model;
}

std::shared_ptr<Core::ShapeModel> ParseOneCellConnector(
    const XmlElement& cxnSp,
    const XmlElement& fromEl,
    const XmlElement& extEl)
{
    const int fromCol = std::clamp(ParseAnchorInt(fromEl.GetElement(XdrNs + "col")), 0, kMaxExcelColumn);
    const int fromRow = std::clamp(ParseAnchorInt(fromEl.GetElement(XdrNs + "row")), 0, kMaxExcelRow);
    const std::int64_t cx = extEl.IsNull() ? 0 : ParseInt64Attribute(extEl.GetAttribute("cx"));
    const std::int64_t cy = extEl.IsNull() ? 0 : ParseInt64Attribute(extEl.GetAttribute("cy"));

    auto model = std::make_shared<Core::ShapeModel>();
    model->SetName(GetNonVisualName(cxnSp, XdrNs + "nvCxnSpPr"));
    model->SetUpperLeftColumn(fromCol);
    model->SetUpperLeftColumnOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "colOff")));
    model->SetUpperLeftRow(fromRow);
    model->SetUpperLeftRowOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "rowOff")));
    model->SetLowerRightColumn(ComputeClampedLowerRightColumn(fromCol, cx));
    model->SetLowerRightRow(ComputeClampedLowerRightRow(fromRow, cy));
    model->SetExtentCx(cx);
    model->SetExtentCy(cy);
    model->SetGeometryType(GetGeometryType(cxnSp));
    model->SetRawElementXml(cxnSp.ToXmlString());
    return model;
}

std::shared_ptr<Core::ShapeModel> ParseTwoCellGroupShape(
    const XmlElement& grpSp,
    const XmlElement& fromEl,
    const XmlElement& toEl)
{
    auto model = std::make_shared<Core::ShapeModel>();
    model->SetName(GetNonVisualName(grpSp, XdrNs + "nvGrpSpPr"));
    model->SetUpperLeftColumn(ParseAnchorInt(fromEl.GetElement(XdrNs + "col")));
    model->SetUpperLeftColumnOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "colOff")));
    model->SetUpperLeftRow(ParseAnchorInt(fromEl.GetElement(XdrNs + "row")));
    model->SetUpperLeftRowOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "rowOff")));
    model->SetLowerRightColumn(ParseAnchorInt(toEl.GetElement(XdrNs + "col")));
    model->SetLowerRightColumnOffset(ParseAnchorInt64(toEl.GetElement(XdrNs + "colOff")));
    model->SetLowerRightRow(ParseAnchorInt(toEl.GetElement(XdrNs + "row")));
    model->SetLowerRightRowOffset(ParseAnchorInt64(toEl.GetElement(XdrNs + "rowOff")));
    model->SetRawElementXml(grpSp.ToXmlString());
    return model;
}

std::shared_ptr<Core::ShapeModel> ParseOneCellGroupShape(
    const XmlElement& grpSp,
    const XmlElement& fromEl,
    const XmlElement& extEl)
{
    const int fromCol = std::clamp(ParseAnchorInt(fromEl.GetElement(XdrNs + "col")), 0, kMaxExcelColumn);
    const int fromRow = std::clamp(ParseAnchorInt(fromEl.GetElement(XdrNs + "row")), 0, kMaxExcelRow);
    const std::int64_t cx = extEl.IsNull() ? 0 : ParseInt64Attribute(extEl.GetAttribute("cx"));
    const std::int64_t cy = extEl.IsNull() ? 0 : ParseInt64Attribute(extEl.GetAttribute("cy"));

    auto model = std::make_shared<Core::ShapeModel>();
    model->SetName(GetNonVisualName(grpSp, XdrNs + "nvGrpSpPr"));
    model->SetUpperLeftColumn(fromCol);
    model->SetUpperLeftColumnOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "colOff")));
    model->SetUpperLeftRow(fromRow);
    model->SetUpperLeftRowOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "rowOff")));
    model->SetLowerRightColumn(ComputeClampedLowerRightColumn(fromCol, cx));
    model->SetLowerRightRow(ComputeClampedLowerRightRow(fromRow, cy));
    model->SetExtentCx(cx);
    model->SetExtentCy(cy);
    model->SetRawElementXml(grpSp.ToXmlString());
    return model;
}

void LoadTwoCellAnchorShapes(Core::WorksheetModel& worksheetModel, const XmlElement& drawingRoot)
{
    for (const auto& anchor : drawingRoot.GetElements(XdrNs + "twoCellAnchor")) {
        const auto fromEl = anchor.GetElement(XdrNs + "from");
        const auto toEl = anchor.GetElement(XdrNs + "to");
        if (fromEl.IsNull() || toEl.IsNull()) {
            continue;
        }

        const auto sp = anchor.GetElement(XdrNs + "sp");
        if (!sp.IsNull()) {
            worksheetModel.GetShapes().push_back(ParseTwoCellShape(sp, fromEl, toEl));
            continue;
        }

        const auto grpSp = anchor.GetElement(XdrNs + "grpSp");
        if (!grpSp.IsNull()) {
            worksheetModel.GetShapes().push_back(ParseTwoCellGroupShape(grpSp, fromEl, toEl));
            continue;
        }

        const auto cxnSp = anchor.GetElement(XdrNs + "cxnSp");
        if (!cxnSp.IsNull()) {
            worksheetModel.GetShapes().push_back(ParseTwoCellConnector(cxnSp, fromEl, toEl));
        }
    }
}

void LoadOneCellAnchorShapes(Core::WorksheetModel& worksheetModel, const XmlElement& drawingRoot)
{
    for (const auto& anchor : drawingRoot.GetElements(XdrNs + "oneCellAnchor")) {
        const auto fromEl = anchor.GetElement(XdrNs + "from");
        if (fromEl.IsNull()) {
            continue;
        }
        const auto extEl = anchor.GetElement(XdrNs + "ext");

        const auto sp = anchor.GetElement(XdrNs + "sp");
        if (!sp.IsNull()) {
            worksheetModel.GetShapes().push_back(ParseOneCellShape(sp, fromEl, extEl));
            continue;
        }

        const auto grpSp = anchor.GetElement(XdrNs + "grpSp");
        if (!grpSp.IsNull()) {
            worksheetModel.GetShapes().push_back(ParseOneCellGroupShape(grpSp, fromEl, extEl));
            continue;
        }

        const auto cxnSp = anchor.GetElement(XdrNs + "cxnSp");
        if (!cxnSp.IsNull()) {
            worksheetModel.GetShapes().push_back(ParseOneCellConnector(cxnSp, fromEl, extEl));
        }
    }
}

// ---------------------------------------------------------------------------
// Chart loading helpers
// ---------------------------------------------------------------------------

bool IsChartGraphicFrame(const XmlElement& graphicFrame)
{
    const auto graphic = graphicFrame.GetElement(ANs + "graphic");
    if (graphic.IsNull()) {
        return false;
    }
    const auto graphicData = graphic.GetElement(ANs + "graphicData");
    if (graphicData.IsNull()) {
        return false;
    }
    const auto uriAttr = graphicData.GetAttribute("uri");
    return !uriAttr.IsNull() &&
           EqualsIgnoreCase(uriAttr.GetValue(), XlsxWorkbookPictures::ChartGraphicDataUri);
}

bool IsChartExGraphicFrame(const XmlElement& graphicFrame)
{
    const auto graphic = graphicFrame.GetElement(ANs + "graphic");
    if (graphic.IsNull()) {
        return false;
    }
    const auto graphicData = graphic.GetElement(ANs + "graphicData");
    if (graphicData.IsNull()) {
        return false;
    }
    const auto uriAttr = graphicData.GetAttribute("uri");
    return !uriAttr.IsNull() &&
           EqualsIgnoreCase(uriAttr.GetValue(), XlsxWorkbookPictures::ChartExGraphicDataUri);
}

std::string GetChartRelationshipId(const XmlElement& graphicFrame)
{
    const auto graphic = graphicFrame.GetElement(ANs + "graphic");
    if (graphic.IsNull()) {
        return {};
    }
    const auto graphicData = graphic.GetElement(ANs + "graphicData");
    if (graphicData.IsNull()) {
        return {};
    }
    auto chartEl = graphicData.GetElement(ChartNs + "chart");
    if (chartEl.IsNull()) {
        chartEl = graphicData.GetElement(ChartExNs + "chart");
    }
    if (chartEl.IsNull()) {
        return {};
    }
    const auto idAttr = chartEl.GetAttribute(RelationshipNs + "id");
    return idAttr.IsNull() ? std::string() : idAttr.GetValue();
}

std::string GetChartName(const XmlElement& graphicFrame)
{
    return GetNonVisualName(graphicFrame, XdrNs + "nvGraphicFramePr");
}

ChartType DetectChartType(std::string_view rawXml, bool isChartEx) noexcept
{
    if (rawXml.empty()) {
        return ChartType::Unknown;
    }

    if (isChartEx || rawXml.find("2014/chartex") != std::string_view::npos) {
        auto hasLayout = [rawXml](std::string_view id) {
            const std::string dq = "layoutId=\"" + std::string(id) + "\"";
            const std::string sq = "layoutId='" + std::string(id) + "'";
            return rawXml.find(dq) != std::string_view::npos ||
                   rawXml.find(sq) != std::string_view::npos;
        };
        if (hasLayout("waterfall")) return ChartType::Waterfall;
        if (hasLayout("treemap")) return ChartType::Treemap;
        if (hasLayout("sunburst")) return ChartType::Sunburst;
        if (hasLayout("boxWhisker")) return ChartType::BoxAndWhisker;
        if (hasLayout("funnel")) return ChartType::Funnel;
        if (hasLayout("regionMap") || hasLayout("map")) return ChartType::Map;
        if (hasLayout("clusteredColumn") || hasLayout("paretoLine") || hasLayout("histogram")) {
            return ChartType::Histogram;
        }
    }

    auto hasTag = [rawXml](std::string_view prefixed, std::string_view bare) {
        return rawXml.find(prefixed) != std::string_view::npos ||
               rawXml.find(bare) != std::string_view::npos;
    };

    if (hasTag("<c:barChart", "<barChart")) {
        return rawXml.find("barDir val=\"bar\"") != std::string_view::npos
            ? ChartType::Bar
            : ChartType::Column;
    }
    if (hasTag("<c:bar3DChart", "<bar3DChart")) {
        return rawXml.find("barDir val=\"bar\"") != std::string_view::npos
            ? ChartType::Bar3D
            : ChartType::Column3D;
    }
    if (hasTag("<c:lineChart", "<lineChart")) return ChartType::Line;
    if (hasTag("<c:line3DChart", "<line3DChart")) return ChartType::Line3D;
    if (hasTag("<c:areaChart", "<areaChart")) return ChartType::Area;
    if (hasTag("<c:area3DChart", "<area3DChart")) return ChartType::Area3D;
    if (hasTag("<c:pie3DChart", "<pie3DChart")) return ChartType::Pie3D;
    if (hasTag("<c:pieChart", "<pieChart")) return ChartType::Pie;
    if (hasTag("<c:doughnutChart", "<doughnutChart")) return ChartType::Doughnut;
    if (hasTag("<c:scatterChart", "<scatterChart")) return ChartType::Scatter;
    if (hasTag("<c:bubbleChart", "<bubbleChart")) return ChartType::Bubble;
    if (hasTag("<c:radarChart", "<radarChart")) return ChartType::Radar;
    if (hasTag("<c:stockChart", "<stockChart")) return ChartType::Stock;
    if (hasTag("<c:surface3DChart", "<surface3DChart")) {
        return rawXml.find("wireframe val=\"1\"") != std::string_view::npos
            ? ChartType::SurfaceWireframe3D
            : ChartType::Surface3D;
    }
    if (hasTag("<c:surfaceChart", "<surfaceChart")) return ChartType::Contour;

    return ChartType::Unknown;
}

void LoadChartCompanionFiles(
    Core::ChartModel& model,
    std::string_view chartUri,
    const ZipArchive& archive,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName)
{
    const std::string chartRelsUri = BuildRelsUri(chartUri);
    const auto relsEntry = XlsxWorkbookArchiveHelpers::GetEntry(archive, chartRelsUri);
    if (relsEntry.IsNull()) {
        return;
    }

    const auto relsDoc = XlsxWorkbookArchiveHelpers::LoadDocument(relsEntry);
    if (relsDoc.IsNull() || relsDoc.GetRoot().IsNull()) {
        return;
    }

    for (const auto& rel : relsDoc.GetRoot().GetElements(PackageRelationshipNs + "Relationship")) {
        const auto idAttr = rel.GetAttribute("Id");
        const auto typeAttr = rel.GetAttribute("Type");
        const auto targetAttr = rel.GetAttribute("Target");
        if (idAttr.IsNull() || typeAttr.IsNull() || targetAttr.IsNull() ||
            idAttr.GetValue().empty() || targetAttr.GetValue().empty()) {
            continue;
        }

        const std::string& relId = idAttr.GetValue();
        const std::string& type = typeAttr.GetValue();
        const std::string& target = targetAttr.GetValue();

        const bool isXmlCompanion =
            EqualsIgnoreCase(type, XlsxWorkbookPictures::ChartStyleRelationshipType) ||
            EqualsIgnoreCase(type, XlsxWorkbookPictures::ChartColorStyleRelationshipType) ||
            EqualsIgnoreCase(type, XlsxWorkbookPictures::ChartUserShapesRelationshipType);

        if (isXmlCompanion) {
            const std::string companionUri = XlsxWorkbookArchiveHelpers::ResolvePartUri(chartUri, target);
            const auto companionEntry = XlsxWorkbookArchiveHelpers::GetEntry(archive, companionUri);
            if (companionEntry.IsNull()) {
                continue;
            }

            Core::ChartCompanionFile companion;
            companion.SetRelationshipId(relId);
            companion.SetRelationshipType(type);
            companion.SetFileName(target);
            companion.SetRawContent(XlsxWorkbookArchiveHelpers::ReadEntryTextUtf8(companionEntry));
            model.GetCompanionFiles().push_back(std::move(companion));
        } else if (EqualsIgnoreCase(type, XlsxWorkbookPictures::ImageRelationshipType)) {
            const std::string imageUri = XlsxWorkbookArchiveHelpers::ResolvePartUri(chartUri, target);
            const auto imageEntry = XlsxWorkbookArchiveHelpers::GetEntry(archive, imageUri);
            if (imageEntry.IsNull()) {
                LoadIssue issue(
                    "CHT-R002",
                    DiagnosticSeverity::Recoverable,
                    "Chart '" + model.GetName() + "' references companion image '" + imageUri +
                        "' but the image part was not found.",
                    true);
                issue.SetSheetName(sheetName);
                XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
                continue;
            }

            const auto& imageData = imageEntry.Open();
            if (imageData.empty()) {
                LoadIssue issue(
                    "CHT-R003",
                    DiagnosticSeverity::Recoverable,
                    "Chart '" + model.GetName() + "' references companion image '" + imageUri +
                        "' but the image part was empty.",
                    true);
                issue.SetSheetName(sheetName);
                XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
                continue;
            }

            Core::ChartCompanionFile companion;
            companion.SetRelationshipId(relId);
            companion.SetRelationshipType(type);
            companion.SetFileName(target);
            companion.SetBinaryContent(imageData);
            model.GetCompanionFiles().push_back(std::move(companion));
        }
    }
}

std::shared_ptr<Core::ChartModel> LoadChartForRelationship(
    const std::string& relationshipId,
    const std::string& chartName,
    const XmlElement& rawContainerElement,
    const DrawingChartTargets& chartTargets,
    const ZipArchive& archive,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName)
{
    const ChartTarget* target = chartTargets.Find(relationshipId);
    if (target == nullptr) {
        LoadIssue issue(
            "CHT-L001",
            DiagnosticSeverity::LossyRecoverable,
            "Chart relationship '" + relationshipId + "' could not be resolved; chart was dropped.",
            true,
            true);
        issue.SetSheetName(sheetName);
        XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
        return nullptr;
    }

    const auto chartEntry = XlsxWorkbookArchiveHelpers::GetEntry(archive, target->uri);
    if (chartEntry.IsNull()) {
        LoadIssue issue(
            "CHT-R001",
            DiagnosticSeverity::Recoverable,
            std::string(target->isChartEx ? "ChartEx" : "Chart") + " part '" + target->uri +
                "' was not found; chart was skipped.",
            true);
        issue.SetSheetName(sheetName);
        XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
        return nullptr;
    }

    std::string rawChartXml = XlsxWorkbookArchiveHelpers::ReadEntryTextUtf8(chartEntry);

    auto model = std::make_shared<Core::ChartModel>();
    model->SetName(chartName);
    model->SetChartType(DetectChartType(rawChartXml, target->isChartEx));
    model->SetRawChartXml(std::move(rawChartXml));
    model->SetIsChartEx(target->isChartEx);
    model->SetOriginalRId(relationshipId);
    if (!rawContainerElement.IsNull()) {
        model->SetRawGraphicFrameXml(rawContainerElement.ToXmlString());
    }

    LoadChartCompanionFiles(*model, target->uri, archive, diagnostics, options, sheetName);
    return model;
}

std::shared_ptr<Core::ChartModel> ParseChart(
    const XmlElement& graphicFrame,
    const XmlElement& rawContainerElement,
    const XmlElement& fromEl,
    const XmlElement& toEl,
    const XmlElement& extEl,
    const DrawingChartTargets& chartTargets,
    const ZipArchive& archive,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName)
{
    const std::string rId = GetChartRelationshipId(graphicFrame);
    if (rId.empty()) {
        return nullptr;
    }

    auto model = LoadChartForRelationship(
        rId, GetChartName(graphicFrame), rawContainerElement,
        chartTargets, archive, diagnostics, options, sheetName);
    if (!model) {
        return nullptr;
    }

    if (!toEl.IsNull()) {
        model->SetUpperLeftColumn(ParseAnchorInt(fromEl.GetElement(XdrNs + "col")));
        model->SetUpperLeftColumnOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "colOff")));
        model->SetUpperLeftRow(ParseAnchorInt(fromEl.GetElement(XdrNs + "row")));
        model->SetUpperLeftRowOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "rowOff")));
        model->SetLowerRightColumn(ParseAnchorInt(toEl.GetElement(XdrNs + "col")));
        model->SetLowerRightColumnOffset(ParseAnchorInt64(toEl.GetElement(XdrNs + "colOff")));
        model->SetLowerRightRow(ParseAnchorInt(toEl.GetElement(XdrNs + "row")));
        model->SetLowerRightRowOffset(ParseAnchorInt64(toEl.GetElement(XdrNs + "rowOff")));
    } else if (!extEl.IsNull()) {
        const int fromCol = std::clamp(ParseAnchorInt(fromEl.GetElement(XdrNs + "col")), 0, kMaxExcelColumn);
        const int fromRow = std::clamp(ParseAnchorInt(fromEl.GetElement(XdrNs + "row")), 0, kMaxExcelRow);
        const std::int64_t cx = ParseInt64Attribute(extEl.GetAttribute("cx"));
        const std::int64_t cy = ParseInt64Attribute(extEl.GetAttribute("cy"));
        model->SetUpperLeftColumn(fromCol);
        model->SetUpperLeftColumnOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "colOff")));
        model->SetUpperLeftRow(fromRow);
        model->SetUpperLeftRowOffset(ParseAnchorInt64(fromEl.GetElement(XdrNs + "rowOff")));
        model->SetLowerRightColumn(ComputeClampedLowerRightColumn(fromCol, cx));
        model->SetLowerRightRow(ComputeClampedLowerRightRow(fromRow, cy));
        model->SetExtentCx(cx);
        model->SetExtentCy(cy);
    }

    return model;
}

void LoadTwoCellAnchorCharts(
    Core::WorksheetModel& worksheetModel,
    const XmlElement& drawingRoot,
    const DrawingChartTargets& chartTargets,
    const ZipArchive& archive,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName)
{
    for (const auto& anchor : drawingRoot.GetElements(XdrNs + "twoCellAnchor")) {
        const auto fromEl = anchor.GetElement(XdrNs + "from");
        const auto toEl = anchor.GetElement(XdrNs + "to");
        if (fromEl.IsNull() || toEl.IsNull()) {
            continue;
        }

        const auto gf = anchor.GetElement(XdrNs + "graphicFrame");
        if (!gf.IsNull() && IsChartGraphicFrame(gf)) {
            auto model = ParseChart(
                gf, XmlElement(), fromEl, toEl, XmlElement(),
                chartTargets, archive, diagnostics, options, sheetName);
            if (model) {
                worksheetModel.GetCharts().push_back(std::move(model));
            }
            continue;
        }

        const auto altContent = anchor.GetElement(McNs + "AlternateContent");
        if (!altContent.IsNull()) {
            const auto choice = altContent.GetElement(McNs + "Choice");
            const auto choiceGf = choice.IsNull() ? XmlElement() : choice.GetElement(XdrNs + "graphicFrame");
            if (!choiceGf.IsNull() && IsChartExGraphicFrame(choiceGf)) {
                auto model = ParseChart(
                    choiceGf, altContent, fromEl, toEl, XmlElement(),
                    chartTargets, archive, diagnostics, options, sheetName);
                if (model) {
                    worksheetModel.GetCharts().push_back(std::move(model));
                }
            }
        }
    }
}

void LoadOneCellAnchorCharts(
    Core::WorksheetModel& worksheetModel,
    const XmlElement& drawingRoot,
    const DrawingChartTargets& chartTargets,
    const ZipArchive& archive,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName)
{
    for (const auto& anchor : drawingRoot.GetElements(XdrNs + "oneCellAnchor")) {
        const auto fromEl = anchor.GetElement(XdrNs + "from");
        if (fromEl.IsNull()) {
            continue;
        }
        const auto extEl = anchor.GetElement(XdrNs + "ext");

        const auto gf = anchor.GetElement(XdrNs + "graphicFrame");
        if (!gf.IsNull() && IsChartGraphicFrame(gf)) {
            auto model = ParseChart(
                gf, XmlElement(), fromEl, XmlElement(), extEl,
                chartTargets, archive, diagnostics, options, sheetName);
            if (model) {
                worksheetModel.GetCharts().push_back(std::move(model));
            }
            continue;
        }

        const auto altContent = anchor.GetElement(McNs + "AlternateContent");
        if (!altContent.IsNull()) {
            const auto choice = altContent.GetElement(McNs + "Choice");
            const auto choiceGf = choice.IsNull() ? XmlElement() : choice.GetElement(XdrNs + "graphicFrame");
            if (!choiceGf.IsNull() && IsChartExGraphicFrame(choiceGf)) {
                auto model = ParseChart(
                    choiceGf, altContent, fromEl, XmlElement(), extEl,
                    chartTargets, archive, diagnostics, options, sheetName);
                if (model) {
                    worksheetModel.GetCharts().push_back(std::move(model));
                }
            }
        }
    }
}

void LoadPreservedRawShapeCharts(
    Core::WorksheetModel& worksheetModel,
    const DrawingChartTargets& chartTargets,
    const ZipArchive& archive,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName)
{
    std::unordered_set<std::string> claimedRIds;
    for (const auto& chart : worksheetModel.GetCharts()) {
        if (!chart->GetOriginalRId().empty()) {
            claimedRIds.insert(chart->GetOriginalRId());
        }
    }

    std::vector<std::string> unclaimedIds;
    for (const auto& target : chartTargets.ordered) {
        if (claimedRIds.count(target.id) == 0) {
            unclaimedIds.push_back(target.id);
        }
    }
    std::sort(unclaimedIds.begin(), unclaimedIds.end());

    for (const auto& relId : unclaimedIds) {
        auto model = LoadChartForRelationship(
            relId, std::string(), XmlElement(),
            chartTargets, archive, diagnostics, options, sheetName);
        if (model) {
            worksheetModel.GetPreservedCharts().push_back(std::move(model));
        }
    }
}

// ---------------------------------------------------------------------------
// Preserved drawing relationships (e.g. shape hyperlinks)
// ---------------------------------------------------------------------------

void CollectReferencedDrawingRelationshipIds(
    const std::string& rawXml,
    std::unordered_set<std::string>& outIds)
{
    if (rawXml.empty()) {
        return;
    }

    const std::string kRelId = RelationshipNs + "id";
    const std::string kRelEmbed = RelationshipNs + "embed";
    const std::string kRelLink = RelationshipNs + "link";

    try {
        const XmlElement root = XmlElement::Parse(rawXml);
        for (const auto& elem : root.GetDescendantsAndSelf()) {
            for (const auto& [name, value] : elem.GetAttributes()) {
                if ((name == kRelId || name == kRelEmbed || name == kRelLink) && !value.empty()) {
                    outIds.insert(value);
                }
            }
        }
    } catch (...) {
        // Ignore unparseable fragments.
    }
}

void LoadPreservedDrawingRelationships(
    Core::WorksheetModel& worksheetModel,
    const ZipArchive& archive,
    std::string_view drawingUri)
{
    worksheetModel.GetPreservedDrawingRelationships().clear();

    std::unordered_set<std::string> referencedIds;
    for (const auto& shape : worksheetModel.GetShapes()) {
        CollectReferencedDrawingRelationshipIds(shape->GetRawElementXml(), referencedIds);
        CollectReferencedDrawingRelationshipIds(shape->GetRawTxBodyXml(), referencedIds);
    }
    for (const auto& chart : worksheetModel.GetCharts()) {
        CollectReferencedDrawingRelationshipIds(chart->GetRawGraphicFrameXml(), referencedIds);
    }

    if (referencedIds.empty()) {
        return;
    }

    const auto relsEntry = XlsxWorkbookArchiveHelpers::GetEntry(archive, BuildRelsUri(drawingUri));
    if (relsEntry.IsNull()) {
        return;
    }

    const auto relsDoc = XlsxWorkbookArchiveHelpers::LoadDocument(relsEntry);
    if (relsDoc.IsNull() || relsDoc.GetRoot().IsNull()) {
        return;
    }

    for (const auto& rel : relsDoc.GetRoot().GetElements(PackageRelationshipNs + "Relationship")) {
        const auto idAttr = rel.GetAttribute("Id");
        const auto typeAttr = rel.GetAttribute("Type");
        const auto targetAttr = rel.GetAttribute("Target");
        if (idAttr.IsNull() || typeAttr.IsNull() || targetAttr.IsNull() ||
            idAttr.GetValue().empty() || typeAttr.GetValue().empty() || targetAttr.GetValue().empty()) {
            continue;
        }

        const std::string& id = idAttr.GetValue();
        const std::string& type = typeAttr.GetValue();
        if (referencedIds.count(id) == 0) {
            continue;
        }
        if (EqualsIgnoreCase(type, XlsxWorkbookPictures::ImageRelationshipType) ||
            EqualsIgnoreCase(type, XlsxWorkbookPictures::ChartRelationshipType) ||
            EqualsIgnoreCase(type, XlsxWorkbookPictures::ChartExRelationshipType)) {
            continue;
        }

        auto model = std::make_shared<Core::DrawingRelationshipModel>();
        model->SetOriginalRId(id);
        model->SetRelationshipType(type);
        model->SetTarget(targetAttr.GetValue());
        const auto targetModeAttr = rel.GetAttribute("TargetMode");
        if (!targetModeAttr.IsNull()) {
            model->SetTargetMode(targetModeAttr.GetValue());
        }
        worksheetModel.GetPreservedDrawingRelationships().push_back(std::move(model));
    }
}

}  // namespace

void XlsxWorkbookPicturesLoader::LoadPictures(
    Core::WorksheetModel& worksheetModel,
    const XmlElement& worksheetRoot,
    const ZipArchive& archive,
    std::string_view worksheetUri,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName)
{
    (void)worksheetRoot;

    worksheetModel.GetPictures().clear();
    worksheetModel.GetShapeImages().clear();
    worksheetModel.GetShapes().clear();
    worksheetModel.GetCharts().clear();
    worksheetModel.GetPreservedCharts().clear();
    worksheetModel.GetPreservedDrawingRelationships().clear();

    const std::string drawingUri = FindDrawingUri(archive, worksheetUri);
    if (drawingUri.empty()) {
        return;
    }

    const auto drawingEntry = XlsxWorkbookArchiveHelpers::GetEntry(archive, drawingUri);
    if (drawingEntry.IsNull()) {
        LoadIssue issue(
            "PIC-R001",
            DiagnosticSeverity::Recoverable,
            "Drawing part '" + drawingUri + "' was referenced but not found; pictures were skipped.",
            true);
        issue.SetSheetName(sheetName);
        XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
        return;
    }

    const auto drawingDocument = XlsxWorkbookArchiveHelpers::LoadDocument(drawingEntry);
    const auto& drawingRoot = drawingDocument.GetRoot();
    if (drawingRoot.IsNull()) {
        return;
    }

    const auto imageTargets = LoadDrawingImageTargets(archive, drawingUri);
    const auto chartTargets = LoadDrawingChartTargets(archive, drawingUri);

    LoadTwoCellAnchorPictures(worksheetModel, drawingRoot, imageTargets, archive, diagnostics, options, sheetName);
    LoadOneCellAnchorPictures(worksheetModel, drawingRoot, imageTargets, archive, diagnostics, options, sheetName);
    LoadShapeImages(worksheetModel, imageTargets, archive);
    LoadTwoCellAnchorShapes(worksheetModel, drawingRoot);
    LoadOneCellAnchorShapes(worksheetModel, drawingRoot);
    LoadTwoCellAnchorCharts(worksheetModel, drawingRoot, chartTargets, archive, diagnostics, options, sheetName);
    LoadOneCellAnchorCharts(worksheetModel, drawingRoot, chartTargets, archive, diagnostics, options, sheetName);
    LoadPreservedRawShapeCharts(worksheetModel, chartTargets, archive, diagnostics, options, sheetName);
    LoadPreservedDrawingRelationships(worksheetModel, archive, drawingUri);
}

}}  // namespace Aspose::Cells_FOSS
