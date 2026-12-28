#include "XlsxSavePlan.h"
#include "XlsxWorkbookComments.h"
#include "XlsxWorkbookPictures.h"
#include "XlsxWorkbookTables.h"

#include "aspose/cells_foss/WorkbookSaveException.h"
#include "aspose/cells_foss/XmlElement.h"
#include "aspose/cells_foss/XlsxWorkbookArchiveHelpers.h"
#include "aspose/cells_foss/XlsxWorkbookHyperlinks.h"
#include "aspose/cells_foss/XlsxWorkbookSerializerCommon.h"
#include "aspose/cells_foss/core/ChartModel.h"
#include "aspose/cells_foss/core/DrawingRelationshipModel.h"
#include "aspose/cells_foss/core/PictureModel.h"
#include "aspose/cells_foss/core/ShapeImageModel.h"
#include "aspose/cells_foss/core/WorksheetModel.h"

#include <cctype>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

namespace {

using Attrs = std::vector<std::pair<std::string, std::string>>;
using Children = std::vector<XmlElement>;

const std::string kOfficeDocumentRelType =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
const std::string kHyperlinkRelType =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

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

std::string NormalizeArchivePathKey(std::string_view path)
{
    while (!path.empty() && path.front() == '/') {
        path.remove_prefix(1);
    }
    std::string key;
    key.reserve(path.size());
    for (char ch : path) {
        if (ch == '\\') {
            key.push_back('/');
        } else {
            key.push_back(static_cast<char>(std::tolower(static_cast<unsigned char>(ch))));
        }
    }
    return key;
}

XmlDocument BuildRelationshipsXml(const std::vector<SaveRelationshipEntry>& entries)
{
    const auto& relNs = XlsxWorkbookSerializerCommon::PackageRelationshipNs;
    auto root = XmlElement::MakeElement(relNs + "Relationships", Attrs{}, Children{});
    for (const auto& entry : entries) {
        Attrs attrs{
            {"Id", entry.id},
            {"Type", entry.type},
            {"Target", entry.target},
        };
        if (!entry.targetMode.empty()) {
            attrs.emplace_back("TargetMode", entry.targetMode);
        }
        root.AddChild(XmlElement::MakeElement(relNs + "Relationship", std::move(attrs), Children{}));
    }
    return XmlDocument::Build(root);
}

void RegisterPart(WorkbookSavePlan& plan, const std::string& path)
{
    const std::string key = NormalizeArchivePathKey(path);
    if (!plan.plannedPartPathSet.insert(key).second) {
        throw WorkbookSaveException("Duplicate package part path planned: " + path);
    }
    plan.plannedPartPaths.push_back(path);
}

void RegisterImageExtension(
    WorkbookSavePlan& plan,
    std::unordered_set<std::string>& seenExtensions,
    std::string_view rawExt)
{
    std::string ext = AsciiToLower(rawExt);
    if (ext.empty()) {
        ext = "bin";
    }
    if (ext == "rels" || ext == "xml" || ext == "vml") {
        return;
    }
    if (seenExtensions.insert(ext).second) {
        plan.imageExtensions.push_back(std::move(ext));
    }
}

bool WorksheetHasDrawing(const Core::WorksheetModel& ws) noexcept
{
    return !ws.GetPictures().empty() ||
           !ws.GetShapes().empty() ||
           !ws.GetCharts().empty() ||
           !ws.GetPreservedCharts().empty();
}

void PlanChartAndCompanions(
    WorkbookSavePlan& plan,
    WorksheetSavePlan& wsPlan,
    std::unordered_set<std::string>& seenImageExtensions,
    const Core::ChartModel& chart,
    bool isPreserved,
    std::size_t sourceIndex,
    int globalChartNumber,
    int drawingRelIndex,
    int& userShapesDrawingCounter)
{
    const std::string chartNumStr = std::to_string(globalChartNumber);
    const std::string chartFileName = chart.GetIsChartEx()
        ? ("chartEx" + chartNumStr + ".xml")
        : ("chart" + chartNumStr + ".xml");
    const std::string chartPartPath = "xl/charts/" + chartFileName;
    const std::string chartRelType = chart.GetIsChartEx()
        ? XlsxWorkbookPictures::ChartExRelationshipType
        : XlsxWorkbookPictures::ChartRelationshipType;
    const std::string chartContentType = chart.GetIsChartEx()
        ? XlsxWorkbookPictures::ChartExContentType
        : XlsxWorkbookPictures::ChartContentType;

    RegisterPart(plan, chartPartPath);
    plan.contentTypeOverrides.push_back({"/" + chartPartPath, chartContentType});

    wsPlan.drawingRelationships.push_back({
        "rId" + std::to_string(drawingRelIndex),
        chartRelType,
        "../charts/" + chartFileName,
        {},
        NormalizeArchivePathKey(chartPartPath),
    });

    PlannedChartFile planned;
    planned.globalChartNumber = globalChartNumber;
    planned.isPreserved = isPreserved;
    planned.sourceIndex = sourceIndex;
    planned.chartPartPath = chartPartPath;

    const auto& companions = chart.GetCompanionFiles();
    if (!companions.empty()) {
        planned.chartRelsPath = "xl/charts/_rels/" + chartFileName + ".rels";
        RegisterPart(plan, planned.chartRelsPath);

        planned.companions.reserve(companions.size());
        planned.relationships.reserve(companions.size());

        for (std::size_t c = 0; c < companions.size(); ++c) {
            const auto& companion = companions[c];
            std::string companionPath;
            std::string relsTarget;

            if (EqualsIgnoreCase(companion.GetRelationshipType(),
                                 XlsxWorkbookPictures::ImageRelationshipType)) {
                const std::string imageFileName =
                    XlsxWorkbookPictures::BuildChartCompanionImageFileName(
                        companion.GetFileName(),
                        globalChartNumber,
                        companion.GetRelationshipId());
                companionPath = "xl/media/" + imageFileName;
                relsTarget = "../media/" + imageFileName;
                RegisterPart(plan, companionPath);
                RegisterImageExtension(
                    plan,
                    seenImageExtensions,
                    XlsxWorkbookPictures::GetCompanionFileExtension(imageFileName));
            } else if (companion.GetFileName().find('/') != std::string::npos) {
                ++userShapesDrawingCounter;
                const std::string drawingName =
                    "drawing" + std::to_string(userShapesDrawingCounter) + ".xml";
                companionPath = "xl/drawings/" + drawingName;
                relsTarget = "../drawings/" + drawingName;
                RegisterPart(plan, companionPath);
                plan.contentTypeOverrides.push_back({
                    "/" + companionPath,
                    XlsxWorkbookPictures::GetCompanionContentType(companion.GetRelationshipType()),
                });
            } else {
                const std::string newFileName =
                    XlsxWorkbookPictures::RenumberCompanionFileName(
                        companion.GetFileName(), globalChartNumber);
                companionPath = XlsxWorkbookPictures::ResolveCompanionPath(newFileName);
                relsTarget = newFileName;
                RegisterPart(plan, companionPath);
                plan.contentTypeOverrides.push_back({
                    "/" + companionPath,
                    XlsxWorkbookPictures::GetCompanionContentType(companion.GetRelationshipType()),
                });
            }

            planned.companions.push_back({c, companionPath, relsTarget});
            planned.relationships.push_back({
                companion.GetRelationshipId(),
                companion.GetRelationshipType(),
                relsTarget,
                {},
                NormalizeArchivePathKey(companionPath),
            });
        }
    }

    wsPlan.charts.push_back(std::move(planned));
}

void ValidateRelationshipList(
    const std::vector<SaveRelationshipEntry>& relationships,
    const std::unordered_set<std::string>& plannedParts,
    std::string_view contextName)
{
    std::unordered_set<std::string> seenIds;
    for (const auto& rel : relationships) {
        if (rel.id.empty()) {
            throw WorkbookSaveException(
                "Empty relationship ID in " + std::string(contextName) + ".");
        }
        if (!seenIds.insert(rel.id).second) {
            throw WorkbookSaveException(
                "Duplicate relationship ID '" + rel.id + "' in " + std::string(contextName) + ".");
        }
        if (!EqualsIgnoreCase(rel.targetMode, "External") &&
            (rel.target.empty() || rel.target[0] != '#')) {
            if (rel.resolvedPartPath.empty() ||
                plannedParts.count(rel.resolvedPartPath) == 0) {
                throw WorkbookSaveException(
                    "Dangling internal relationship '" + rel.id + "' -> '" + rel.target +
                    "' in " + std::string(contextName) + ".");
            }
        }
    }
}

}  // namespace

WorkbookSavePlan WorkbookSavePlan::Build(
    const Core::WorkbookModel& model,
    bool hasSharedStrings,
    bool hasCoreProperties,
    bool hasExtendedProperties)
{
    WorkbookSavePlan plan;
    plan.hasCoreProperties = hasCoreProperties;
    plan.hasExtendedProperties = hasExtendedProperties;
    plan.hasSharedStrings = hasSharedStrings;
    plan.hasStyles = true;
    plan.hasTheme = !model.GetRawThemeXml().empty();

    std::unordered_set<std::string> seenImageExtensions;

    // Fixed top-level package parts
    RegisterPart(plan, "[Content_Types].xml");
    RegisterPart(plan, "_rels/.rels");
    RegisterPart(plan, "xl/workbook.xml");
    RegisterPart(plan, "xl/_rels/workbook.xml.rels");

    plan.contentTypeOverrides.push_back({
        "/xl/workbook.xml",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    });

    // Root relationships
    plan.rootRelationships.push_back({
        "rId1",
        kOfficeDocumentRelType,
        "xl/workbook.xml",
        {},
        NormalizeArchivePathKey("xl/workbook.xml"),
    });

    int rootRelId = 2;
    if (plan.hasCoreProperties) {
        RegisterPart(plan, "docProps/core.xml");
        plan.contentTypeOverrides.push_back({
            "/docProps/core.xml",
            "application/vnd.openxmlformats-package.core-properties+xml",
        });
        plan.rootRelationships.push_back({
            "rId" + std::to_string(rootRelId++),
            XlsxWorkbookSerializerCommon::CorePropertiesRelationshipType,
            "docProps/core.xml",
            {},
            NormalizeArchivePathKey("docProps/core.xml"),
        });
    }

    if (plan.hasExtendedProperties) {
        RegisterPart(plan, "docProps/app.xml");
        plan.contentTypeOverrides.push_back({
            "/docProps/app.xml",
            "application/vnd.openxmlformats-officedocument.extended-properties+xml",
        });
        plan.rootRelationships.push_back({
            "rId" + std::to_string(rootRelId++),
            XlsxWorkbookSerializerCommon::ExtendedPropertiesRelationshipType,
            "docProps/app.xml",
            {},
            NormalizeArchivePathKey("docProps/app.xml"),
        });
    }

    const auto& worksheets = model.GetWorksheets();

    // Count total worksheet drawings upfront so chartUserShapes drawings are numbered strictly after them.
    int totalDrawingCount = 0;
    for (const auto& ws : worksheets) {
        if (WorksheetHasDrawing(*ws)) {
            ++totalDrawingCount;
        }
    }
    int userShapesDrawingCounter = totalDrawingCount;

    // Workbook relationships: Worksheets [1..S] -> SharedStrings? -> Styles -> Theme? -> ExternalLinks
    int wbRelId = 1;
    int globalTableCount = 0;
    int globalDrawingCount = 0;
    int globalPictureCount = 0;
    int globalChartCount = 0;
    int globalCommentSheetCount = 0;
    plan.worksheets.reserve(worksheets.size());

    for (std::size_t i = 0; i < worksheets.size(); ++i) {
        const auto& ws = *worksheets[i];
        const int sheetNum = static_cast<int>(i) + 1;
        const std::string sheetRelId = "rId" + std::to_string(wbRelId++);
        const std::string partPath = "xl/worksheets/sheet" + std::to_string(sheetNum) + ".xml";
        const std::string relsPath =
            "xl/worksheets/_rels/sheet" + std::to_string(sheetNum) + ".xml.rels";

        RegisterPart(plan, partPath);
        plan.contentTypeOverrides.push_back({
            "/" + partPath,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
        });

        plan.workbookRelationships.push_back({
            sheetRelId,
            XlsxWorkbookSerializerCommon::WorksheetRelationshipType,
            "worksheets/sheet" + std::to_string(sheetNum) + ".xml",
            {},
            NormalizeArchivePathKey(partPath),
        });

        WorksheetSavePlan wsPlan;
        wsPlan.sheetNumber = sheetNum;
        wsPlan.workbookRelId = sheetRelId;
        wsPlan.partPath = partPath;
        wsPlan.relsPath = relsPath;

        // Worksheet-level relationships:
        // ExternalHyperlinks [1..H] -> Tables [H+1..H+T] -> Drawing [H+T+1]? -> Comments + VML [H+T+D+1..H+T+D+2]?
        const auto orderedLinks =
            XlsxWorkbookHyperlinks::GetOrderedHyperlinks(ws.GetHyperlinks());
        int wsRelId = 1;
        for (const auto& link : orderedLinks) {
            if (link.GetAddress().empty()) {
                continue;
            }
            wsPlan.relationships.push_back({
                "rId" + std::to_string(wsRelId++),
                kHyperlinkRelType,
                link.GetAddress(),
                "External",
                {},
            });
            ++wsPlan.externalHyperlinkCount;
        }

        // Tables [H+1 .. H+T]
        wsPlan.tableFileOffset = globalTableCount;
        const auto& tables = ws.GetListObjects();
        wsPlan.tableRelIds.reserve(tables.size());
        wsPlan.tablePartPaths.reserve(tables.size());
        for (std::size_t t = 0; t < tables.size(); ++t) {
            const int globalTableNum = ++globalTableCount;
            const std::string tableNumStr = std::to_string(globalTableNum);
            const std::string tablePartPath = "xl/tables/table" + tableNumStr + ".xml";
            const std::string tableRelId = "rId" + std::to_string(wsRelId++);

            RegisterPart(plan, tablePartPath);
            plan.contentTypeOverrides.push_back({
                "/" + tablePartPath,
                XlsxWorkbookTables::TableContentType,
            });
            wsPlan.relationships.push_back({
                tableRelId,
                XlsxWorkbookTables::TableRelationshipType,
                "../tables/table" + tableNumStr + ".xml",
                {},
                NormalizeArchivePathKey(tablePartPath),
            });
            wsPlan.tableRelIds.push_back(tableRelId);
            wsPlan.tablePartPaths.push_back(tablePartPath);
        }

        // Drawing [H+T+1]?
        wsPlan.pictureFileOffset = globalPictureCount;
        wsPlan.chartFileOffset = globalChartCount;

        if (WorksheetHasDrawing(ws)) {
            const int drawingNum = ++globalDrawingCount;
            const std::string drawingNumStr = std::to_string(drawingNum);
            wsPlan.drawingNumber = drawingNum;
            wsPlan.drawingPartPath = "xl/drawings/drawing" + drawingNumStr + ".xml";
            wsPlan.drawingRelsPath = "xl/drawings/_rels/drawing" + drawingNumStr + ".xml.rels";
            wsPlan.drawingRelId = "rId" + std::to_string(wsRelId++);

            RegisterPart(plan, wsPlan.drawingPartPath);
            plan.contentTypeOverrides.push_back({
                "/" + wsPlan.drawingPartPath,
                XlsxWorkbookPictures::DrawingContentType,
            });
            wsPlan.relationships.push_back({
                wsPlan.drawingRelId,
                XlsxWorkbookPictures::DrawingRelationshipType,
                "../drawings/drawing" + drawingNumStr + ".xml",
                {},
                NormalizeArchivePathKey(wsPlan.drawingPartPath),
            });

            int drawingRelId = 1;

            // Media: Pictures followed by ShapeImages
            const auto& pictures = ws.GetPictures();
            const auto& shapeImages = ws.GetShapeImages();
            wsPlan.mediaPartPaths.reserve(pictures.size() + shapeImages.size());

            for (std::size_t p = 0; p < pictures.size(); ++p) {
                const int globalPicNum = ++globalPictureCount;
                const std::string ext = pictures[p]->GetImageExtension().empty()
                    ? std::string("bin")
                    : pictures[p]->GetImageExtension();
                const std::string mediaFileName = "image" + std::to_string(globalPicNum) + "." + ext;
                const std::string mediaPath = "xl/media/" + mediaFileName;

                RegisterPart(plan, mediaPath);
                RegisterImageExtension(plan, seenImageExtensions, ext);
                wsPlan.mediaPartPaths.push_back(mediaPath);
                wsPlan.drawingRelationships.push_back({
                    "rId" + std::to_string(drawingRelId++),
                    XlsxWorkbookPictures::ImageRelationshipType,
                    "../media/" + mediaFileName,
                    {},
                    NormalizeArchivePathKey(mediaPath),
                });
            }

            for (std::size_t s = 0; s < shapeImages.size(); ++s) {
                const int globalPicNum = ++globalPictureCount;
                const std::string ext = shapeImages[s]->GetExtension().empty()
                    ? std::string("bin")
                    : shapeImages[s]->GetExtension();
                const std::string mediaFileName = "image" + std::to_string(globalPicNum) + "." + ext;
                const std::string mediaPath = "xl/media/" + mediaFileName;

                RegisterPart(plan, mediaPath);
                RegisterImageExtension(plan, seenImageExtensions, ext);
                wsPlan.mediaPartPaths.push_back(mediaPath);
                wsPlan.drawingRelationships.push_back({
                    "rId" + std::to_string(drawingRelId++),
                    XlsxWorkbookPictures::ImageRelationshipType,
                    "../media/" + mediaFileName,
                    {},
                    NormalizeArchivePathKey(mediaPath),
                });
            }

            // Charts followed by PreservedCharts
            const auto& charts = ws.GetCharts();
            const auto& preservedCharts = ws.GetPreservedCharts();
            wsPlan.charts.reserve(charts.size() + preservedCharts.size());

            for (std::size_t k = 0; k < charts.size(); ++k) {
                const int globalChartNum = ++globalChartCount;
                PlanChartAndCompanions(
                    plan, wsPlan, seenImageExtensions,
                    *charts[k], false, k, globalChartNum,
                    drawingRelId++, userShapesDrawingCounter);
            }

            for (std::size_t m = 0; m < preservedCharts.size(); ++m) {
                const int globalChartNum = ++globalChartCount;
                PlanChartAndCompanions(
                    plan, wsPlan, seenImageExtensions,
                    *preservedCharts[m], true, m, globalChartNum,
                    drawingRelId++, userShapesDrawingCounter);
            }

            // PreservedDrawingRelationships (e.g. shape hyperlinks)
            const auto& preservedDrawingRels = ws.GetPreservedDrawingRelationships();
            for (std::size_t n = 0; n < preservedDrawingRels.size(); ++n) {
                const auto& rel = *preservedDrawingRels[n];
                std::string resolved;
                if (!EqualsIgnoreCase(rel.GetTargetMode(), "External") &&
                    !rel.GetTarget().empty() && rel.GetTarget()[0] != '#') {
                    resolved = NormalizeArchivePathKey(
                        XlsxWorkbookArchiveHelpers::ResolvePartUri(
                            "/" + wsPlan.drawingPartPath, rel.GetTarget()));
                }
                wsPlan.drawingRelationships.push_back({
                    "rId" + std::to_string(drawingRelId++),
                    rel.GetRelationshipType(),
                    rel.GetTarget(),
                    rel.GetTargetMode(),
                    std::move(resolved),
                });
            }

            // Emit drawing .rels whenever ANY drawing relationship exists, including preserved shape hyperlinks.
            if (!wsPlan.drawingRelationships.empty()) {
                RegisterPart(plan, wsPlan.drawingRelsPath);
            }
        }

        // Comments + VML Drawing [H+T+D+1, H+T+D+2]
        if (!ws.GetComments().empty()) {
            const int commentNum = ++globalCommentSheetCount;
            const std::string commentNumStr = std::to_string(commentNum);
            wsPlan.commentFileNumber = commentNum;
            plan.hasVmlDrawings = true;

            wsPlan.commentsPartPath = "xl/comments" + commentNumStr + ".xml";
            wsPlan.commentsRelId = "rId" + std::to_string(wsRelId++);
            RegisterPart(plan, wsPlan.commentsPartPath);
            plan.contentTypeOverrides.push_back({
                "/" + wsPlan.commentsPartPath,
                XlsxWorkbookComments::CommentsContentType,
            });
            wsPlan.relationships.push_back({
                wsPlan.commentsRelId,
                XlsxWorkbookComments::CommentsRelationshipType,
                "../comments" + commentNumStr + ".xml",
                {},
                NormalizeArchivePathKey(wsPlan.commentsPartPath),
            });

            wsPlan.vmlDrawingPartPath = "xl/drawings/vmlDrawing" + commentNumStr + ".vml";
            wsPlan.vmlDrawingRelId = "rId" + std::to_string(wsRelId++);
            RegisterPart(plan, wsPlan.vmlDrawingPartPath);
            wsPlan.relationships.push_back({
                wsPlan.vmlDrawingRelId,
                XlsxWorkbookComments::VmlDrawingRelationshipType,
                "../drawings/vmlDrawing" + commentNumStr + ".vml",
                {},
                NormalizeArchivePathKey(wsPlan.vmlDrawingPartPath),
            });
        }

        if (!wsPlan.relationships.empty()) {
            RegisterPart(plan, relsPath);
        }

        plan.worksheets.push_back(std::move(wsPlan));
    }

    if (plan.hasSharedStrings) {
        plan.sharedStringsRelId = "rId" + std::to_string(wbRelId++);
        RegisterPart(plan, "xl/sharedStrings.xml");
        plan.contentTypeOverrides.push_back({
            "/xl/sharedStrings.xml",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml",
        });
        plan.workbookRelationships.push_back({
            plan.sharedStringsRelId,
            XlsxWorkbookSerializerCommon::SharedStringsRelationshipType,
            "sharedStrings.xml",
            {},
            NormalizeArchivePathKey("xl/sharedStrings.xml"),
        });
    }

    // Styles is ALWAYS emitted in v26.7.0
    plan.stylesRelId = "rId" + std::to_string(wbRelId++);
    RegisterPart(plan, "xl/styles.xml");
    plan.contentTypeOverrides.push_back({
        "/xl/styles.xml",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
    });
    plan.workbookRelationships.push_back({
        plan.stylesRelId,
        XlsxWorkbookSerializerCommon::StylesRelationshipType,
        "styles.xml",
        {},
        NormalizeArchivePathKey("xl/styles.xml"),
    });

    if (plan.hasTheme) {
        plan.themeRelId = "rId" + std::to_string(wbRelId++);
        RegisterPart(plan, "xl/theme/theme1.xml");
        plan.contentTypeOverrides.push_back({
            "/xl/theme/theme1.xml",
            XlsxWorkbookSerializerCommon::ThemeContentType,
        });
        plan.workbookRelationships.push_back({
            plan.themeRelId,
            XlsxWorkbookSerializerCommon::ThemeRelationshipType,
            "theme/theme1.xml",
            {},
            NormalizeArchivePathKey("xl/theme/theme1.xml"),
        });
    }

    plan.externalLinkBaseRId = wbRelId;
    const auto& externalLinks = model.GetExternalLinks();
    plan.externalLinkRelIds.reserve(externalLinks.size());
    for (std::size_t i = 0; i < externalLinks.size(); ++i) {
        const std::string extNum = std::to_string(i + 1);
        const std::string relId = "rId" + std::to_string(wbRelId++);
        const std::string partPath = "xl/externalLinks/externalLink" + extNum + ".xml";
        RegisterPart(plan, partPath);
        if (!externalLinks[i].GetRawRelsXml().empty()) {
            RegisterPart(plan, "xl/externalLinks/_rels/externalLink" + extNum + ".xml.rels");
        }
        plan.contentTypeOverrides.push_back({
            "/" + partPath,
            XlsxWorkbookSerializerCommon::ExternalLinkContentType,
        });
        plan.workbookRelationships.push_back({
            relId,
            XlsxWorkbookSerializerCommon::ExternalLinkRelationshipType,
            "externalLinks/externalLink" + extNum + ".xml",
            {},
            NormalizeArchivePathKey(partPath),
        });
        plan.externalLinkRelIds.push_back(relId);
    }

    return plan;
}

void WorkbookSavePlan::Validate() const
{
    ValidateRelationshipList(rootRelationships, plannedPartPathSet, "_rels/.rels");
    ValidateRelationshipList(workbookRelationships, plannedPartPathSet, "xl/_rels/workbook.xml.rels");
    for (const auto& ws : worksheets) {
        ValidateRelationshipList(ws.relationships, plannedPartPathSet, ws.relsPath);
        if (!ws.drawingRelationships.empty()) {
            ValidateRelationshipList(ws.drawingRelationships, plannedPartPathSet, ws.drawingRelsPath);
        }
        for (const auto& chart : ws.charts) {
            if (!chart.relationships.empty()) {
                ValidateRelationshipList(chart.relationships, plannedPartPathSet, chart.chartRelsPath);
            }
        }
    }
}

XmlDocument WorkbookSavePlan::BuildContentTypesDocument() const
{
    const auto& ctNs = XlsxWorkbookSerializerCommon::ContentTypeNs;
    auto root = XmlElement::MakeElement(
        ctNs + "Types",
        Attrs{},
        Children{
            XmlElement::MakeElement(ctNs + "Default",
                Attrs{{"Extension", "rels"},
                      {"ContentType", "application/vnd.openxmlformats-package.relationships+xml"}},
                Children{}),
            XmlElement::MakeElement(ctNs + "Default",
                Attrs{{"Extension", "xml"},
                      {"ContentType", "application/xml"}},
                Children{}),
        });

    if (hasVmlDrawings) {
        root.AddChild(XmlElement::MakeElement(
            ctNs + "Default",
            Attrs{{"Extension", "vml"},
                  {"ContentType", XlsxWorkbookComments::VmlDrawingContentType}},
            Children{}));
    }

    for (const auto& ext : imageExtensions) {
        root.AddChild(XmlElement::MakeElement(
            ctNs + "Default",
            Attrs{{"Extension", ext},
                  {"ContentType", XlsxWorkbookPictures::ContentTypeFromExtension(ext)}},
            Children{}));
    }

    for (const auto& ov : contentTypeOverrides) {
        root.AddChild(XmlElement::MakeElement(
            ctNs + "Override",
            Attrs{{"PartName", ov.partName},
                  {"ContentType", ov.contentType}},
            Children{}));
    }

    return XmlDocument::Build(root);
}

XmlDocument WorkbookSavePlan::BuildRootRelationshipsDocument() const
{
    return BuildRelationshipsXml(rootRelationships);
}

XmlDocument WorkbookSavePlan::BuildWorkbookRelationshipsDocument() const
{
    return BuildRelationshipsXml(workbookRelationships);
}

XmlDocument WorkbookSavePlan::BuildWorksheetRelationshipsDocument(std::size_t sheetIndex) const
{
    if (sheetIndex >= worksheets.size() || worksheets[sheetIndex].relationships.empty()) {
        return XmlDocument();
    }
    return BuildRelationshipsXml(worksheets[sheetIndex].relationships);
}

XmlDocument WorkbookSavePlan::BuildDrawingRelationshipsDocument(std::size_t sheetIndex) const
{
    if (sheetIndex >= worksheets.size() || worksheets[sheetIndex].drawingRelationships.empty()) {
        return XmlDocument();
    }
    return BuildRelationshipsXml(worksheets[sheetIndex].drawingRelationships);
}

XmlDocument WorkbookSavePlan::BuildChartRelationshipsDocument(
    std::size_t sheetIndex,
    std::size_t chartIndex) const
{
    if (sheetIndex >= worksheets.size() ||
        chartIndex >= worksheets[sheetIndex].charts.size() ||
        worksheets[sheetIndex].charts[chartIndex].relationships.empty()) {
        return XmlDocument();
    }
    return BuildRelationshipsXml(worksheets[sheetIndex].charts[chartIndex].relationships);
}

}}  // namespace Aspose::Cells_FOSS
