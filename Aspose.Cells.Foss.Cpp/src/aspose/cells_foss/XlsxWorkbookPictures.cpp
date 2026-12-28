#include "XlsxWorkbookPictures.h"

#include "aspose/cells_foss/XlsxWorkbookSerializerCommon.h"
#include "aspose/cells_foss/core/ChartModel.h"
#include "aspose/cells_foss/core/DrawingRelationshipModel.h"
#include "aspose/cells_foss/core/InvariantNumber.h"
#include "aspose/cells_foss/core/PictureModel.h"
#include "aspose/cells_foss/core/ShapeImageModel.h"
#include "aspose/cells_foss/core/ShapeModel.h"
#include "aspose/cells_foss/core/WorksheetModel.h"

#include <algorithm>
#include <cctype>
#include <cstdint>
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

constexpr std::int64_t kDefaultColWidthEmu = 609600LL;
constexpr std::int64_t kDefaultRowHeightEmu = 190500LL;

const XNamespace& XdrNs = XlsxWorkbookPictures::XdrNs;
const XNamespace& ANs = XlsxWorkbookPictures::ANs;
const XNamespace& ChartNs = XlsxWorkbookPictures::ChartNs;
const XNamespace& ChartExNs = XlsxWorkbookPictures::ChartExNs;
const XNamespace& RelationshipNs = XlsxWorkbookSerializerCommon::RelationshipNs;

const XNamespace kChart2012Ns("http://schemas.microsoft.com/office/drawing/2012/chart");
const XNamespace kDrawing2014Ns("http://schemas.microsoft.com/office/drawing/2014/main");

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

std::string_view GetLocalName(std::string_view clarkName) noexcept
{
    if (!clarkName.empty() && clarkName[0] == '{') {
        const auto close = clarkName.find('}');
        if (close != std::string_view::npos) {
            return clarkName.substr(close + 1);
        }
    }
    return clarkName;
}

XmlElement MakeTextElement(std::string qualifiedName, std::string text)
{
    auto elem = XmlElement::MakeElement(std::move(qualifiedName));
    auto textNode = std::make_shared<XmlNodeData>();
    textNode->isTextNode = true;
    textNode->text = std::move(text);
    elem.AddChild(XmlElement::MakeElement(std::move(textNode)));
    return elem;
}

bool TryNormalizeGuid(std::string_view input, std::string& outFormatted)
{
    // Trim ASCII whitespace
    while (!input.empty() && std::isspace(static_cast<unsigned char>(input.front()))) {
        input.remove_prefix(1);
    }
    while (!input.empty() && std::isspace(static_cast<unsigned char>(input.back()))) {
        input.remove_suffix(1);
    }

    if (input.size() >= 2 &&
        ((input.front() == '{' && input.back() == '}') ||
         (input.front() == '(' && input.back() == ')'))) {
        input.remove_prefix(1);
        input.remove_suffix(1);
    }

    std::string hex;
    hex.reserve(32);

    if (input.size() == 32) {
        for (char ch : input) {
            if (!std::isxdigit(static_cast<unsigned char>(ch))) {
                return false;
            }
            hex.push_back(static_cast<char>(std::toupper(static_cast<unsigned char>(ch))));
        }
    } else if (input.size() == 36) {
        for (std::size_t i = 0; i < 36; ++i) {
            const char ch = input[i];
            if (i == 8 || i == 13 || i == 18 || i == 23) {
                if (ch != '-') {
                    return false;
                }
            } else {
                if (!std::isxdigit(static_cast<unsigned char>(ch))) {
                    return false;
                }
                hex.push_back(static_cast<char>(std::toupper(static_cast<unsigned char>(ch))));
            }
        }
    } else {
        return false;
    }

    outFormatted.clear();
    outFormatted.reserve(38);
    outFormatted.push_back('{');
    outFormatted.append(hex, 0, 8);
    outFormatted.push_back('-');
    outFormatted.append(hex, 8, 4);
    outFormatted.push_back('-');
    outFormatted.append(hex, 12, 4);
    outFormatted.push_back('-');
    outFormatted.append(hex, 16, 4);
    outFormatted.push_back('-');
    outFormatted.append(hex, 20, 12);
    outFormatted.push_back('}');
    return true;
}

void UpdateMaxDrawingObjectId(const std::string& rawXml, int& maxExistingId)
{
    if (rawXml.empty()) {
        return;
    }
    try {
        XmlElement root = XmlElement::Parse(rawXml);
        const std::string cNvPrName = XdrNs + "cNvPr";
        for (const auto& elem : root.GetDescendantsAndSelf()) {
            if (elem.GetName() != cNvPrName) {
                continue;
            }
            const auto idAttr = elem.GetAttribute("id");
            if (idAttr.IsNull()) {
                continue;
            }
            int parsedId = 0;
            if (Core::InvariantNumber::TryParseInt(idAttr.GetValue(), parsedId) &&
                parsedId > maxExistingId) {
                maxExistingId = parsedId;
            }
        }
    } catch (...) {
        // Ignore unparseable fragments.
    }
}

int GetNextGeneratedObjectIdStart(const Core::WorksheetModel& worksheet)
{
    int maxExistingId = 0;
    for (const auto& shape : worksheet.GetShapes()) {
        UpdateMaxDrawingObjectId(shape->GetRawElementXml(), maxExistingId);
    }
    for (const auto& chart : worksheet.GetCharts()) {
        if (chart->GetIsChartEx()) {
            UpdateMaxDrawingObjectId(chart->GetRawGraphicFrameXml(), maxExistingId);
        }
    }
    for (const auto& chart : worksheet.GetPreservedCharts()) {
        UpdateMaxDrawingObjectId(chart->GetRawGraphicFrameXml(), maxExistingId);
    }
    return maxExistingId + 1;
}

std::unordered_map<std::string, std::string> BuildRelationshipIdMap(const Core::WorksheetModel& worksheet)
{
    std::unordered_map<std::string, std::string> map;
    const auto& pictures = worksheet.GetPictures();
    const auto& shapeImages = worksheet.GetShapeImages();
    const auto& charts = worksheet.GetCharts();
    const auto& preservedCharts = worksheet.GetPreservedCharts();
    const auto& preservedRels = worksheet.GetPreservedDrawingRelationships();

    for (std::size_t i = 0; i < pictures.size(); ++i) {
        const auto& originalRId = pictures[i]->GetOriginalRId();
        if (!originalRId.empty()) {
            const std::string newRId = "rId" + std::to_string(i + 1);
            if (originalRId != newRId) {
                map[originalRId] = newRId;
            }
        }
    }

    for (std::size_t j = 0; j < shapeImages.size(); ++j) {
        const auto& originalRId = shapeImages[j]->GetOriginalRId();
        if (!originalRId.empty()) {
            const std::string newRId = "rId" + std::to_string(pictures.size() + j + 1);
            if (originalRId != newRId) {
                map[originalRId] = newRId;
            }
        }
    }

    std::size_t relIndex = pictures.size() + shapeImages.size();
    for (std::size_t k = 0; k < charts.size(); ++k) {
        const auto& originalRId = charts[k]->GetOriginalRId();
        if (!originalRId.empty()) {
            const std::string newRId = "rId" + std::to_string(relIndex + k + 1);
            if (originalRId != newRId) {
                map[originalRId] = newRId;
            }
        }
    }

    relIndex += charts.size();
    for (std::size_t m = 0; m < preservedCharts.size(); ++m) {
        const auto& originalRId = preservedCharts[m]->GetOriginalRId();
        if (!originalRId.empty()) {
            const std::string newRId = "rId" + std::to_string(relIndex + m + 1);
            if (originalRId != newRId) {
                map[originalRId] = newRId;
            }
        }
    }

    relIndex += preservedCharts.size();
    for (std::size_t n = 0; n < preservedRels.size(); ++n) {
        const auto& originalRId = preservedRels[n]->GetOriginalRId();
        if (!originalRId.empty()) {
            const std::string newRId = "rId" + std::to_string(relIndex + n + 1);
            if (originalRId != newRId) {
                map[originalRId] = newRId;
            }
        }
    }

    return map;
}

void NormalizeDescendantNamespaces(XmlElement& root)
{
    const std::string xdrPrefix = "{" + XdrNs.GetUri() + "}";
    for (auto& element : root.GetDescendantsAndSelf()) {
        const std::string& name = element.GetName();
        if (name.size() > xdrPrefix.size() &&
            name.compare(0, xdrPrefix.size(), xdrPrefix) == 0) {
            element.SetName(ANs + name.substr(xdrPrefix.size()));
        }
    }
}

void NormalizeShapeTransformElements(XmlElement& root)
{
    const std::string spPrName = XdrNs + "spPr";
    const std::string xdrXfrmName = XdrNs + "xfrm";
    const std::string prstGeomName = ANs + "prstGeom";
    for (auto& element : root.GetDescendantsAndSelf()) {
        if (element.GetName() != spPrName) {
            continue;
        }
        auto prstGeom = element.GetElement(prstGeomName);
        if (!prstGeom.IsNull() && prstGeom.GetAttribute("prst").GetValue() == "cyl") {
            prstGeom.SetAttribute("prst", "can");
        }
        auto xdrTransform = element.GetElement(xdrXfrmName);
        if (xdrTransform.IsNull()) {
            continue;
        }
        xdrTransform.SetName(ANs + "xfrm");
        NormalizeDescendantNamespaces(xdrTransform);
    }
}

void NormalizeCreationIdAttributes(XmlElement& root)
{
    const std::string creationIdName = kDrawing2014Ns + "creationId";
    for (auto& element : root.GetDescendantsAndSelf()) {
        if (element.GetName() != creationIdName) {
            continue;
        }
        const auto idAttr = element.GetAttribute("id");
        if (idAttr.IsNull() || idAttr.GetValue().empty()) {
            continue;
        }
        std::string normalized;
        if (TryNormalizeGuid(idAttr.GetValue(), normalized)) {
            element.SetAttribute("id", std::move(normalized));
        }
    }
}

// Single-pass namespace-aware remapping: only touches {relNs}id, {relNs}embed, {relNs}link.
void RemapRelationshipIds(
    XmlElement& root,
    const std::unordered_map<std::string, std::string>& rIdMap)
{
    if (root.IsNull() || rIdMap.empty()) {
        return;
    }

    const std::string kRelId = RelationshipNs + "id";
    const std::string kRelEmbed = RelationshipNs + "embed";
    const std::string kRelLink = RelationshipNs + "link";

    for (auto& element : root.GetDescendantsAndSelf()) {
        const auto attrs = element.GetAttributes();
        for (const auto& [name, value] : attrs) {
            if (name == kRelId || name == kRelEmbed || name == kRelLink) {
                const auto it = rIdMap.find(value);
                if (it != rIdMap.end()) {
                    element.SetAttribute(name, it->second);
                }
            }
        }
    }
}

XmlElement BuildAnchorPointElement(
    const std::string& tagName,
    int col,
    std::int64_t colOff,
    int row,
    std::int64_t rowOff)
{
    return XmlElement::MakeElement(
        tagName,
        Attrs{},
        Children{
            MakeTextElement(XdrNs + "col", std::to_string(col)),
            MakeTextElement(XdrNs + "colOff", std::to_string(colOff)),
            MakeTextElement(XdrNs + "row", std::to_string(row)),
            MakeTextElement(XdrNs + "rowOff", std::to_string(rowOff)),
        });
}

XmlElement BuildPicElement(const Core::PictureModel& picture, const std::string& rId, int picId)
{
    std::int64_t cx = picture.GetExtentCx() > 0
        ? picture.GetExtentCx()
        : static_cast<std::int64_t>(picture.GetLowerRightColumn() - picture.GetUpperLeftColumn()) * kDefaultColWidthEmu;
    std::int64_t cy = picture.GetExtentCy() > 0
        ? picture.GetExtentCy()
        : static_cast<std::int64_t>(picture.GetLowerRightRow() - picture.GetUpperLeftRow()) * kDefaultRowHeightEmu;

    if (cx <= 0) {
        cx = kDefaultColWidthEmu;
    }
    if (cy <= 0) {
        cy = kDefaultRowHeightEmu;
    }

    const std::string displayName = picture.GetName().empty()
        ? ("Picture " + std::to_string(picId))
        : picture.GetName();

    auto nvPicPr = XmlElement::MakeElement(
        XdrNs + "nvPicPr",
        Attrs{},
        Children{
            XmlElement::MakeElement(
                XdrNs + "cNvPr",
                Attrs{{"id", std::to_string(picId)}, {"name", displayName}},
                Children{}),
            XmlElement::MakeElement(
                XdrNs + "cNvPicPr",
                Attrs{},
                Children{
                    XmlElement::MakeElement(
                        ANs + "picLocks",
                        Attrs{{"noChangeAspect", "1"}},
                        Children{}),
                }),
        });

    auto blipFill = XmlElement::MakeElement(
        XdrNs + "blipFill",
        Attrs{},
        Children{
            XmlElement::MakeElement(
                ANs + "blip",
                Attrs{{RelationshipNs + "embed", rId}},
                Children{}),
            XmlElement::MakeElement(
                ANs + "stretch",
                Attrs{},
                Children{
                    XmlElement::MakeElement(ANs + "fillRect"),
                }),
        });

    auto spPr = XmlElement::MakeElement(
        XdrNs + "spPr",
        Attrs{},
        Children{
            XmlElement::MakeElement(
                ANs + "xfrm",
                Attrs{},
                Children{
                    XmlElement::MakeElement(ANs + "off", Attrs{{"x", "0"}, {"y", "0"}}, Children{}),
                    XmlElement::MakeElement(
                        ANs + "ext",
                        Attrs{{"cx", std::to_string(cx)}, {"cy", std::to_string(cy)}},
                        Children{}),
                }),
            XmlElement::MakeElement(ANs + "prstGeom", Attrs{{"prst", "rect"}}, Children{}),
        });

    return XmlElement::MakeElement(
        XdrNs + "pic",
        Attrs{},
        Children{std::move(nvPicPr), std::move(blipFill), std::move(spPr)});
}

XmlElement BuildPictureAnchor(const Core::PictureModel& picture, const std::string& rId, int picId)
{
    return XmlElement::MakeElement(
        XdrNs + "twoCellAnchor",
        Attrs{{"editAs", "oneCell"}},
        Children{
            BuildAnchorPointElement(
                XdrNs + "from",
                picture.GetUpperLeftColumn(),
                picture.GetUpperLeftColumnOffset(),
                picture.GetUpperLeftRow(),
                picture.GetUpperLeftRowOffset()),
            BuildAnchorPointElement(
                XdrNs + "to",
                picture.GetLowerRightColumn(),
                picture.GetLowerRightColumnOffset(),
                picture.GetLowerRightRow(),
                picture.GetLowerRightRowOffset()),
            BuildPicElement(picture, rId, picId),
            XmlElement::MakeElement(XdrNs + "clientData"),
        });
}

XmlElement BuildMinimalTxBody()
{
    return XmlElement::MakeElement(
        XdrNs + "txBody",
        Attrs{},
        Children{
            XmlElement::MakeElement(ANs + "bodyPr"),
            XmlElement::MakeElement(ANs + "lstStyle"),
            XmlElement::MakeElement(ANs + "p"),
        });
}

XmlElement BuildDefaultShapeStyle()
{
    return XmlElement::MakeElement(
        XdrNs + "style",
        Attrs{},
        Children{
            XmlElement::MakeElement(
                ANs + "lnRef",
                Attrs{{"idx", "2"}},
                Children{
                    XmlElement::MakeElement(
                        ANs + "schemeClr",
                        Attrs{{"val", "accent1"}},
                        Children{
                            XmlElement::MakeElement(ANs + "shade", Attrs{{"val", "50000"}}, Children{}),
                        }),
                }),
            XmlElement::MakeElement(
                ANs + "fillRef",
                Attrs{{"idx", "1"}},
                Children{
                    XmlElement::MakeElement(ANs + "schemeClr", Attrs{{"val", "accent1"}}, Children{}),
                }),
            XmlElement::MakeElement(
                ANs + "effectRef",
                Attrs{{"idx", "0"}},
                Children{
                    XmlElement::MakeElement(ANs + "schemeClr", Attrs{{"val", "accent1"}}, Children{}),
                }),
            XmlElement::MakeElement(
                ANs + "fontRef",
                Attrs{{"idx", "minor"}},
                Children{
                    XmlElement::MakeElement(ANs + "schemeClr", Attrs{{"val", "lt1"}}, Children{}),
                }),
        });
}

XmlElement BuildSpElement(
    const Core::ShapeModel& shape,
    int shapeId,
    const std::unordered_map<std::string, std::string>& rIdMap)
{
    std::int64_t cx = shape.GetExtentCx() > 0
        ? shape.GetExtentCx()
        : static_cast<std::int64_t>(shape.GetLowerRightColumn() - shape.GetUpperLeftColumn()) * kDefaultColWidthEmu;
    std::int64_t cy = shape.GetExtentCy() > 0
        ? shape.GetExtentCy()
        : static_cast<std::int64_t>(shape.GetLowerRightRow() - shape.GetUpperLeftRow()) * kDefaultRowHeightEmu;

    if (cx <= 0) {
        cx = kDefaultColWidthEmu;
    }
    if (cy <= 0) {
        cy = kDefaultRowHeightEmu;
    }

    const std::string geomType = shape.GetGeometryType().empty() ? std::string("rect") : shape.GetGeometryType();
    const std::string displayName = shape.GetName().empty()
        ? ("Shape " + std::to_string(shapeId))
        : shape.GetName();

    auto sp = XmlElement::MakeElement(
        XdrNs + "sp",
        Attrs{{"macro", ""}, {"textlink", ""}},
        Children{
            XmlElement::MakeElement(
                XdrNs + "nvSpPr",
                Attrs{},
                Children{
                    XmlElement::MakeElement(
                        XdrNs + "cNvPr",
                        Attrs{{"id", std::to_string(shapeId)}, {"name", displayName}},
                        Children{}),
                    XmlElement::MakeElement(XdrNs + "cNvSpPr"),
                }),
            XmlElement::MakeElement(
                XdrNs + "spPr",
                Attrs{},
                Children{
                    XmlElement::MakeElement(
                        ANs + "xfrm",
                        Attrs{},
                        Children{
                            XmlElement::MakeElement(ANs + "off", Attrs{{"x", "0"}, {"y", "0"}}, Children{}),
                            XmlElement::MakeElement(
                                ANs + "ext",
                                Attrs{{"cx", std::to_string(cx)}, {"cy", std::to_string(cy)}},
                                Children{}),
                        }),
                    XmlElement::MakeElement(
                        ANs + "prstGeom",
                        Attrs{{"prst", geomType}},
                        Children{
                            XmlElement::MakeElement(ANs + "avLst"),
                        }),
                }),
        });

    if (!shape.GetRawStyleXml().empty()) {
        try {
            sp.AddChild(XmlElement::Parse(shape.GetRawStyleXml()));
        } catch (...) {
            // Skip malformed style fragment.
        }
    } else {
        sp.AddChild(BuildDefaultShapeStyle());
    }

    if (!shape.GetRawTxBodyXml().empty()) {
        try {
            XmlElement txBody = XmlElement::Parse(shape.GetRawTxBodyXml());
            RemapRelationshipIds(txBody, rIdMap);
            sp.AddChild(std::move(txBody));
        } catch (...) {
            sp.AddChild(BuildMinimalTxBody());
        }
    } else {
        sp.AddChild(BuildMinimalTxBody());
    }

    return sp;
}

XmlElement BuildShapeAnchor(
    const Core::ShapeModel& shape,
    int shapeId,
    const std::unordered_map<std::string, std::string>& rIdMap)
{
    auto anchor = XmlElement::MakeElement(
        XdrNs + "twoCellAnchor",
        Attrs{{"editAs", "oneCell"}},
        Children{
            BuildAnchorPointElement(
                XdrNs + "from",
                shape.GetUpperLeftColumn(),
                shape.GetUpperLeftColumnOffset(),
                shape.GetUpperLeftRow(),
                shape.GetUpperLeftRowOffset()),
            BuildAnchorPointElement(
                XdrNs + "to",
                shape.GetLowerRightColumn(),
                shape.GetLowerRightColumnOffset(),
                shape.GetLowerRightRow(),
                shape.GetLowerRightRowOffset()),
        });

    if (!shape.GetRawElementXml().empty()) {
        try {
            XmlElement elem = XmlElement::Parse(shape.GetRawElementXml());
            NormalizeShapeTransformElements(elem);
            NormalizeCreationIdAttributes(elem);
            RemapRelationshipIds(elem, rIdMap);
            anchor.AddChild(std::move(elem));
        } catch (...) {
            anchor.AddChild(BuildSpElement(shape, shapeId, rIdMap));
        }
    } else {
        anchor.AddChild(BuildSpElement(shape, shapeId, rIdMap));
    }

    anchor.AddChild(XmlElement::MakeElement(XdrNs + "clientData"));
    return anchor;
}

XmlElement BuildGraphicFrameElement(const Core::ChartModel& chart, const std::string& rId, int frameId)
{
    const std::string displayName = chart.GetName().empty()
        ? ("Chart " + std::to_string(frameId))
        : chart.GetName();

    return XmlElement::MakeElement(
        XdrNs + "graphicFrame",
        Attrs{{"macro", ""}},
        Children{
            XmlElement::MakeElement(
                XdrNs + "nvGraphicFramePr",
                Attrs{},
                Children{
                    XmlElement::MakeElement(
                        XdrNs + "cNvPr",
                        Attrs{{"id", std::to_string(frameId)}, {"name", displayName}},
                        Children{}),
                    XmlElement::MakeElement(XdrNs + "cNvGraphicFramePr"),
                }),
            XmlElement::MakeElement(
                XdrNs + "xfrm",
                Attrs{},
                Children{
                    XmlElement::MakeElement(ANs + "off", Attrs{{"x", "0"}, {"y", "0"}}, Children{}),
                    XmlElement::MakeElement(ANs + "ext", Attrs{{"cx", "0"}, {"cy", "0"}}, Children{}),
                }),
            XmlElement::MakeElement(
                ANs + "graphic",
                Attrs{},
                Children{
                    XmlElement::MakeElement(
                        ANs + "graphicData",
                        Attrs{{"uri", XlsxWorkbookPictures::ChartGraphicDataUri}},
                        Children{
                            XmlElement::MakeElement(
                                ChartNs + "chart",
                                Attrs{
                                    {"xmlns:c", ChartNs.GetUri()},
                                    {"xmlns:r", RelationshipNs.GetUri()},
                                    {RelationshipNs + "id", rId},
                                },
                                Children{}),
                        }),
                }),
        });
}

XmlElement BuildChartAnchor(
    const Core::ChartModel& chart,
    const std::string& rId,
    int chartId,
    const std::unordered_map<std::string, std::string>& rIdMap)
{
    auto anchor = XmlElement::MakeElement(
        XdrNs + "twoCellAnchor",
        Attrs{{"editAs", "oneCell"}},
        Children{
            BuildAnchorPointElement(
                XdrNs + "from",
                chart.GetUpperLeftColumn(),
                chart.GetUpperLeftColumnOffset(),
                chart.GetUpperLeftRow(),
                chart.GetUpperLeftRowOffset()),
            BuildAnchorPointElement(
                XdrNs + "to",
                chart.GetLowerRightColumn(),
                chart.GetLowerRightColumnOffset(),
                chart.GetLowerRightRow(),
                chart.GetLowerRightRowOffset()),
        });

    if (chart.GetIsChartEx() && !chart.GetRawGraphicFrameXml().empty()) {
        try {
            XmlElement elem = XmlElement::Parse(chart.GetRawGraphicFrameXml());
            NormalizeShapeTransformElements(elem);
            NormalizeCreationIdAttributes(elem);

            std::unordered_map<std::string, std::string> effectiveMap = rIdMap;
            if (!chart.GetOriginalRId().empty() && chart.GetOriginalRId() != rId) {
                effectiveMap[chart.GetOriginalRId()] = rId;
            }
            RemapRelationshipIds(elem, effectiveMap);
            anchor.AddChild(std::move(elem));
        } catch (...) {
            // Preserve valid anchor if raw XML is unparseable.
        }
    } else {
        anchor.AddChild(BuildGraphicFrameElement(chart, rId, chartId));
    }

    anchor.AddChild(XmlElement::MakeElement(XdrNs + "clientData"));
    return anchor;
}

bool RemoveMatchingDescendants(XmlElement& parent, std::string_view qualifiedName)
{
    bool changed = false;
    auto children = parent.GetChildNodes();
    for (auto& child : children) {
        if (child.IsTextNode()) {
            continue;
        }
        if (child.GetName() == qualifiedName) {
            if (parent.RemoveChild(child)) {
                changed = true;
            }
            continue;
        }
        if (RemoveMatchingDescendants(child, qualifiedName)) {
            changed = true;
        }
    }
    return changed;
}

bool RemoveDirectChildByName(XmlElement& parent, std::string_view qualifiedName)
{
    bool changed = false;
    auto children = parent.GetChildNodes();
    for (auto& child : children) {
        if (!child.IsTextNode() && child.GetName() == qualifiedName) {
            if (parent.RemoveChild(child)) {
                changed = true;
            }
        }
    }
    return changed;
}

bool RemoveEmptyDescendantsByLocalName(XmlElement& parent, std::string_view localName)
{
    bool changed = false;
    auto children = parent.GetChildNodes();
    for (auto& child : children) {
        if (child.IsTextNode()) {
            continue;
        }
        if (RemoveEmptyDescendantsByLocalName(child, localName)) {
            changed = true;
        }
        if (GetLocalName(child.GetName()) == localName && !child.HasChildElements()) {
            if (parent.RemoveChild(child)) {
                changed = true;
            }
        }
    }
    return changed;
}

bool RemoveInvalidChartExtensionChildren(XmlElement& root)
{
    if (root.IsNull()) {
        return false;
    }

    bool changed = false;

    if (RemoveMatchingDescendants(root, kChart2012Ns + "showLeaderLines")) {
        changed = true;
    }

    auto chartElement = root.GetElement(ChartNs + "chart");
    if (!chartElement.IsNull()) {
        if (RemoveDirectChildByName(chartElement, ChartNs + "showDLblsOverMax")) {
            changed = true;
        }
        if (RemoveDirectChildByName(chartElement, ChartNs + "extLst")) {
            changed = true;
        }
    }

    const std::string surfaceChartName = ChartNs + "surfaceChart";
    const std::string varyColorsName = ChartNs + "varyColors";
    const std::string cxSeriesName = ChartExNs + "series";
    const std::string cxValueColorsName = ChartExNs + "valueColors";
    const std::string cxValueColorPositionsName = ChartExNs + "valueColorPositions";

    for (auto& elem : root.GetDescendantsAndSelf()) {
        if (elem.GetName() == surfaceChartName) {
            if (RemoveDirectChildByName(elem, varyColorsName)) {
                changed = true;
            }
        } else if (elem.GetName() == cxSeriesName) {
            if (RemoveDirectChildByName(elem, cxValueColorsName)) {
                changed = true;
            }
            if (RemoveDirectChildByName(elem, cxValueColorPositionsName)) {
                changed = true;
            }
        }
    }

    if (RemoveEmptyDescendantsByLocalName(root, "ext")) {
        changed = true;
    }
    if (RemoveEmptyDescendantsByLocalName(root, "extLst")) {
        changed = true;
    }

    return changed;
}

std::string SanitizeRelationshipId(std::string_view relationshipId)
{
    if (relationshipId.empty()) {
        return "companion";
    }
    std::string out;
    out.reserve(relationshipId.size());
    for (char ch : relationshipId) {
        if (std::isalnum(static_cast<unsigned char>(ch))) {
            out.push_back(ch);
        } else {
            out.push_back('_');
        }
    }
    return out;
}

}  // namespace

// ---------------------------------------------------------------------------
// Image & Shape mapping helpers
// ---------------------------------------------------------------------------

ImageType XlsxWorkbookPictures::ImageTypeFromExtension(std::string_view extension) noexcept
{
    if (EqualsIgnoreCase(extension, "jpeg") || EqualsIgnoreCase(extension, "jpg")) {
        return ImageType::Jpeg;
    }
    if (EqualsIgnoreCase(extension, "png")) {
        return ImageType::Png;
    }
    if (EqualsIgnoreCase(extension, "gif")) {
        return ImageType::Gif;
    }
    if (EqualsIgnoreCase(extension, "bmp")) {
        return ImageType::Bmp;
    }
    return ImageType::Unknown;
}

std::string XlsxWorkbookPictures::DetectImageExtension(const std::vector<std::uint8_t>& data)
{
    if (data.size() >= 2 && data[0] == 0xFF && data[1] == 0xD8) {
        return "jpeg";
    }
    if (data.size() >= 4 &&
        data[0] == 0x89 && data[1] == 0x50 && data[2] == 0x4E && data[3] == 0x47) {
        return "png";
    }
    if (data.size() >= 3 && data[0] == 0x47 && data[1] == 0x49 && data[2] == 0x46) {
        return "gif";
    }
    if (data.size() >= 2 && data[0] == 0x42 && data[1] == 0x4D) {
        return "bmp";
    }
    return "bin";
}

std::string XlsxWorkbookPictures::ContentTypeFromExtension(std::string_view extension)
{
    if (EqualsIgnoreCase(extension, "jpeg") || EqualsIgnoreCase(extension, "jpg")) {
        return "image/jpeg";
    }
    if (EqualsIgnoreCase(extension, "png")) {
        return "image/png";
    }
    if (EqualsIgnoreCase(extension, "gif")) {
        return "image/gif";
    }
    if (EqualsIgnoreCase(extension, "bmp")) {
        return "image/bmp";
    }
    return "application/octet-stream";
}

std::string XlsxWorkbookPictures::AutoShapeTypeToGeometry(AutoShapeType type)
{
    switch (type) {
    case AutoShapeType::Rectangle: return "rect";
    case AutoShapeType::RoundedRectangle: return "roundRect";
    case AutoShapeType::Ellipse: return "ellipse";
    case AutoShapeType::Triangle: return "triangle";
    case AutoShapeType::RightTriangle: return "rtTriangle";
    case AutoShapeType::Diamond: return "diamond";
    case AutoShapeType::Pentagon: return "pentagon";
    case AutoShapeType::Hexagon: return "hexagon";
    case AutoShapeType::Octagon: return "octagon";
    case AutoShapeType::Plus: return "plus";
    case AutoShapeType::Cube: return "cube";
    case AutoShapeType::Cylinder: return "can";
    case AutoShapeType::Heart: return "heart";
    case AutoShapeType::Lightning: return "lightningBolt";
    case AutoShapeType::Sun: return "sun";
    case AutoShapeType::Moon: return "moon";
    case AutoShapeType::Cloud: return "cloud";
    case AutoShapeType::RightArrow: return "rightArrow";
    case AutoShapeType::LeftArrow: return "leftArrow";
    case AutoShapeType::UpArrow: return "upArrow";
    case AutoShapeType::DownArrow: return "downArrow";
    case AutoShapeType::LeftRightArrow: return "leftRightArrow";
    case AutoShapeType::UpDownArrow: return "upDownArrow";
    case AutoShapeType::Star4Point: return "star4";
    case AutoShapeType::Star5Point: return "star5";
    case AutoShapeType::Star6Point: return "star6";
    case AutoShapeType::Star7Point: return "star7";
    case AutoShapeType::Star8Point: return "star8";
    case AutoShapeType::Star10Point: return "star10";
    case AutoShapeType::Star12Point: return "star12";
    case AutoShapeType::Star16Point: return "star16";
    case AutoShapeType::Star24Point: return "star24";
    case AutoShapeType::Star32Point: return "star32";
    case AutoShapeType::TextBox: return "rect";
    case AutoShapeType::MathPlus: return "mathPlus";
    case AutoShapeType::StraightConnector: return "straightConnector1";
    case AutoShapeType::BentConnector: return "bentConnector3";
    case AutoShapeType::CurvedConnector: return "curvedConnector3";
    default: return "rect";
    }
}

AutoShapeType XlsxWorkbookPictures::GeometryToAutoShapeType(std::string_view prst) noexcept
{
    if (prst.empty()) {
        return AutoShapeType::Unknown;
    }
    if (prst == "rect") return AutoShapeType::Rectangle;
    if (prst == "roundRect") return AutoShapeType::RoundedRectangle;
    if (prst == "ellipse") return AutoShapeType::Ellipse;
    if (prst == "triangle") return AutoShapeType::Triangle;
    if (prst == "rtTriangle") return AutoShapeType::RightTriangle;
    if (prst == "diamond") return AutoShapeType::Diamond;
    if (prst == "pentagon") return AutoShapeType::Pentagon;
    if (prst == "hexagon") return AutoShapeType::Hexagon;
    if (prst == "octagon") return AutoShapeType::Octagon;
    if (prst == "plus") return AutoShapeType::Plus;
    if (prst == "cube") return AutoShapeType::Cube;
    if (prst == "can" || prst == "cyl") return AutoShapeType::Cylinder;
    if (prst == "heart") return AutoShapeType::Heart;
    if (prst == "lightningBolt") return AutoShapeType::Lightning;
    if (prst == "sun") return AutoShapeType::Sun;
    if (prst == "moon") return AutoShapeType::Moon;
    if (prst == "cloud") return AutoShapeType::Cloud;
    if (prst == "rightArrow") return AutoShapeType::RightArrow;
    if (prst == "leftArrow") return AutoShapeType::LeftArrow;
    if (prst == "upArrow") return AutoShapeType::UpArrow;
    if (prst == "downArrow") return AutoShapeType::DownArrow;
    if (prst == "leftRightArrow") return AutoShapeType::LeftRightArrow;
    if (prst == "upDownArrow") return AutoShapeType::UpDownArrow;
    if (prst == "star4") return AutoShapeType::Star4Point;
    if (prst == "star5") return AutoShapeType::Star5Point;
    if (prst == "star6") return AutoShapeType::Star6Point;
    if (prst == "star7") return AutoShapeType::Star7Point;
    if (prst == "star8") return AutoShapeType::Star8Point;
    if (prst == "star10") return AutoShapeType::Star10Point;
    if (prst == "star12") return AutoShapeType::Star12Point;
    if (prst == "star16") return AutoShapeType::Star16Point;
    if (prst == "star24") return AutoShapeType::Star24Point;
    if (prst == "star32") return AutoShapeType::Star32Point;
    if (prst == "mathPlus") return AutoShapeType::MathPlus;
    if (prst == "straightConnector1") return AutoShapeType::StraightConnector;
    if (prst == "bentConnector2" || prst == "bentConnector3" ||
        prst == "bentConnector4" || prst == "bentConnector5") {
        return AutoShapeType::BentConnector;
    }
    if (prst == "curvedConnector2" || prst == "curvedConnector3" ||
        prst == "curvedConnector4" || prst == "curvedConnector5") {
        return AutoShapeType::CurvedConnector;
    }
    return AutoShapeType::Unknown;
}

// ---------------------------------------------------------------------------
// Drawing & Chart serialization
// ---------------------------------------------------------------------------

XmlDocument XlsxWorkbookPictures::BuildDrawingDocument(const Core::WorksheetModel& worksheet)
{
    auto root = XmlElement::MakeElement(
        XdrNs + "wsDr",
        Attrs{
            {"xmlns:xdr", XdrNs.GetUri()},
            {"xmlns:a", ANs.GetUri()},
            {"xmlns:r", RelationshipNs.GetUri()},
        },
        Children{});

    int nextGeneratedObjectId = GetNextGeneratedObjectIdStart(worksheet);
    const std::size_t imageCount = worksheet.GetPictures().size() + worksheet.GetShapeImages().size();
    const auto rIdMap = BuildRelationshipIdMap(worksheet);

    for (std::size_t i = 0; i < worksheet.GetPictures().size(); ++i) {
        const std::string rId = "rId" + std::to_string(i + 1);
        const int picId = nextGeneratedObjectId++;
        root.AddChild(BuildPictureAnchor(*worksheet.GetPictures()[i], rId, picId));
    }

    for (std::size_t j = 0; j < worksheet.GetShapes().size(); ++j) {
        const int shapeId = nextGeneratedObjectId++;
        root.AddChild(BuildShapeAnchor(*worksheet.GetShapes()[j], shapeId, rIdMap));
    }

    for (std::size_t k = 0; k < worksheet.GetCharts().size(); ++k) {
        const std::string rId = "rId" + std::to_string(imageCount + k + 1);
        const int chartId = nextGeneratedObjectId++;
        root.AddChild(BuildChartAnchor(*worksheet.GetCharts()[k], rId, chartId, rIdMap));
    }

    return XmlDocument::Build(root);
}

std::string XlsxWorkbookPictures::NormalizeChartXmlForSave(const std::string& rawChartXml)
{
    if (rawChartXml.empty()) {
        return rawChartXml;
    }

    try {
        std::vector<std::uint8_t> bytes(rawChartXml.begin(), rawChartXml.end());
        XmlDocument doc = XmlDocument::Load(bytes);
        XmlElement root = doc.GetRoot();
        if (!RemoveInvalidChartExtensionChildren(root)) {
            return rawChartXml;
        }
        const auto serialized = XmlDocument::Build(root).SaveToUtf8();
        return std::string(serialized.begin(), serialized.end());
    } catch (...) {
        return rawChartXml;
    }
}

std::string XlsxWorkbookPictures::GetCompanionContentType(std::string_view relationshipType)
{
    if (EqualsIgnoreCase(relationshipType, ChartStyleRelationshipType)) {
        return ChartStyleContentType;
    }
    if (EqualsIgnoreCase(relationshipType, ChartColorStyleRelationshipType)) {
        return ChartColorStyleContentType;
    }
    if (EqualsIgnoreCase(relationshipType, ChartUserShapesRelationshipType)) {
        return ChartUserShapesContentType;
    }
    return "application/octet-stream";
}

std::string XlsxWorkbookPictures::RenumberCompanionFileName(std::string_view originalName, int globalNumber)
{
    // Cross-directory paths (e.g. "../drawings/drawing4.xml") are handled separately.
    if (originalName.find('/') != std::string_view::npos) {
        return std::string(originalName);
    }

    const auto suffixStart = originalName.rfind('.');
    if (suffixStart == std::string_view::npos) {
        return std::string(originalName);
    }

    const std::string_view suffix = originalName.substr(suffixStart);
    const std::string_view basePart = originalName.substr(0, suffixStart);
    std::string_view trimmed = basePart;
    while (!trimmed.empty() && std::isdigit(static_cast<unsigned char>(trimmed.back()))) {
        trimmed.remove_suffix(1);
    }

    if (trimmed.empty() || trimmed.size() == basePart.size()) {
        return std::string(originalName);
    }

    return std::string(trimmed) + std::to_string(globalNumber) + std::string(suffix);
}

std::string XlsxWorkbookPictures::ResolveCompanionPath(std::string_view renumberedTarget)
{
    std::string combined = "xl/charts/" + std::string(renumberedTarget);
    std::vector<std::string> stack;
    std::size_t start = 0;
    while (start <= combined.size()) {
        const std::size_t slash = combined.find('/', start);
        const std::string segment = (slash == std::string::npos)
            ? combined.substr(start)
            : combined.substr(start, slash - start);

        if (segment == "..") {
            if (!stack.empty()) {
                stack.pop_back();
            }
        } else if (!segment.empty() && segment != ".") {
            stack.push_back(segment);
        }

        if (slash == std::string::npos) {
            break;
        }
        start = slash + 1;
    }

    std::string result;
    for (std::size_t i = 0; i < stack.size(); ++i) {
        if (i > 0) {
            result.push_back('/');
        }
        result += stack[i];
    }
    return result;
}

std::string XlsxWorkbookPictures::GetCompanionFileExtension(std::string_view target)
{
    if (target.empty()) {
        return {};
    }

    std::string normalized(target);
    std::replace(normalized.begin(), normalized.end(), '\\', '/');
    const auto slash = normalized.rfind('/');
    const std::string_view fileName = (slash == std::string::npos)
        ? std::string_view(normalized)
        : std::string_view(normalized).substr(slash + 1);
    if (fileName.empty()) {
        return {};
    }

    const auto dot = fileName.rfind('.');
    if (dot == std::string_view::npos || dot + 1 >= fileName.size()) {
        return {};
    }
    return AsciiToLower(fileName.substr(dot + 1));
}

std::string XlsxWorkbookPictures::BuildChartCompanionImageFileName(
    std::string_view originalTarget,
    int globalChartNumber,
    std::string_view relationshipId)
{
    const std::string extension = GetCompanionFileExtension(originalTarget);
    const std::string baseName =
        "chart" + std::to_string(globalChartNumber) + "-" + SanitizeRelationshipId(relationshipId);
    if (extension.empty()) {
        return baseName + ".bin";
    }
    return baseName + "." + extension;
}

}}  // namespace Aspose::Cells_FOSS
