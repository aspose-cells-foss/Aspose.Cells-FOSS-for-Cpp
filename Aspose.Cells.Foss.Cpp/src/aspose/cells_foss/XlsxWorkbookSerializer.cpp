#include "aspose/cells_foss/XlsxWorkbookSerializer.h"
#include "XlsxSavePlan.h"
#include "XlsxWorkbookComments.h"
#include "XlsxWorkbookPictures.h"
#include "XlsxWorkbookTables.h"

#include "aspose/cells_foss/CellValue.h"
#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/InvalidFileFormatException.h"
#include "aspose/cells_foss/LoadDiagnostics.h"
#include "aspose/cells_foss/LoadOptions.h"
#include "aspose/cells_foss/SaveFormat.h"
#include "aspose/cells_foss/SaveOptions.h"
#include "aspose/cells_foss/StylesheetLoadContext.h"
#include "aspose/cells_foss/StylesheetSaveContext.h"
#include "aspose/cells_foss/UnsupportedFeatureException.h"
#include "aspose/cells_foss/WorkbookSaveException.h"
#include "aspose/cells_foss/WorksheetDefinedNamesState.h"
#include "aspose/cells_foss/XmlDocument.h"
#include "aspose/cells_foss/XmlElement.h"
#include "aspose/cells_foss/XlsxDocumentProperties.h"
#include "aspose/cells_foss/XlsxWorkbookArchiveHelpers.h"
#include "aspose/cells_foss/XlsxWorkbookDefinedNames.h"
#include "aspose/cells_foss/XlsxWorkbookHyperlinks.h"
#include "aspose/cells_foss/XlsxWorkbookPageSetup.h"
#include "aspose/cells_foss/XlsxWorkbookProperties.h"
#include "aspose/cells_foss/XlsxWorkbookSerializerCommon.h"
#include "aspose/cells_foss/XlsxWorkbookStyles.h"
#include "aspose/cells_foss/XlsxWorkbookWorksheetLoader.h"
#include "aspose/cells_foss/XlsxWorkbookWorksheetWriter.h"
#include "aspose/cells_foss/ZipArchive.h"
#include "aspose/cells_foss/core/CellAddress.h"
#include "aspose/cells_foss/core/CellRecord.h"
#include "aspose/cells_foss/core/CellValueKind.h"
#include "aspose/cells_foss/core/ExternalLinkModel.h"
#include "aspose/cells_foss/core/SharedStringRepository.h"
#include "aspose/cells_foss/core/SheetVisibility.h"
#include "aspose/cells_foss/core/WorkbookModel.h"
#include "aspose/cells_foss/core/WorksheetModel.h"

#include <algorithm>
#include <memory>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

using Core::CellAddress;
using Core::CellRecord;
using Core::CellValueKind;
using Core::ExternalLinkModel;
using Core::SharedStringRepository;
using Core::SheetVisibility;
using Core::WorkbookModel;
using Core::WorksheetModel;

namespace {

const XNamespace& MainNs = XlsxWorkbookSerializerCommon::MainNs;
const XNamespace& RelationshipNs = XlsxWorkbookSerializerCommon::RelationshipNs;

bool IsNullOrWhiteSpace(std::string_view value)
{
    return value.find_first_not_of(" \t\n\r\f\v") == std::string_view::npos;
}

std::string LoadRawTheme(
    const ZipArchive& archive,
    const std::vector<PackageRelationship>& workbookPackageRels)
{
    std::string themeUri = XlsxWorkbookArchiveHelpers::FindPackageRelationshipTargetByType(
        workbookPackageRels, XlsxWorkbookSerializerCommon::ThemeRelationshipType);
    if (themeUri.empty()) {
        themeUri = "/xl/theme/theme1.xml";
    }
    auto entry = XlsxWorkbookArchiveHelpers::GetEntry(archive, themeUri);
    if (entry.IsNull()) {
        return {};
    }
    return XlsxWorkbookArchiveHelpers::ReadEntryTextUtf8(entry);
}

void LoadExternalLinks(
    const ZipArchive& archive,
    const XmlElement& workbookRoot,
    const std::unordered_map<std::string, std::string>& workbookRelationships,
    WorkbookModel& workbookModel)
{
    auto externalReferencesElement = workbookRoot.GetElement(MainNs + "externalReferences");
    if (externalReferencesElement.IsNull()) {
        return;
    }

    const auto extRefs = externalReferencesElement.GetElements(MainNs + "externalReference");
    for (const auto& extRef : extRefs) {
        auto rIdAttr = extRef.GetAttribute(RelationshipNs + "id");
        if (rIdAttr.IsNull()) {
            rIdAttr = extRef.GetAttribute("id");
        }
        if (rIdAttr.IsNull() || rIdAttr.GetValue().empty()) {
            continue;
        }

        const auto it = workbookRelationships.find(rIdAttr.GetValue());
        if (it == workbookRelationships.end()) {
            continue;
        }

        const std::string& partUri = it->second;
        auto partEntry = XlsxWorkbookArchiveHelpers::GetEntry(archive, partUri);
        if (partEntry.IsNull()) {
            continue;
        }

        std::string rawXml = XlsxWorkbookArchiveHelpers::ReadEntryTextUtf8(partEntry);

        std::string_view normalizedUri = partUri;
        while (!normalizedUri.empty() && normalizedUri.front() == '/') {
            normalizedUri.remove_prefix(1);
        }
        const auto lastSlash = normalizedUri.rfind('/');
        const std::string directory =
            lastSlash != std::string_view::npos
                ? std::string(normalizedUri.substr(0, lastSlash + 1))
                : std::string();
        const std::string fileName =
            lastSlash != std::string_view::npos
                ? std::string(normalizedUri.substr(lastSlash + 1))
                : std::string(normalizedUri);
        const std::string relsUri = "/" + directory + "_rels/" + fileName + ".rels";

        std::string rawRelsXml;
        auto relsEntry = XlsxWorkbookArchiveHelpers::GetEntry(archive, relsUri);
        if (!relsEntry.IsNull()) {
            rawRelsXml = XlsxWorkbookArchiveHelpers::ReadEntryTextUtf8(relsEntry);
        }

        ExternalLinkModel linkModel;
        linkModel.SetRawXml(std::move(rawXml));
        linkModel.SetRawRelsXml(std::move(rawRelsXml));
        workbookModel.GetExternalLinks().push_back(std::move(linkModel));
    }
}

}  // anonymous namespace

// ---------------------------------------------------------------------------
// XlsxWorkbookSerializer::Save
// ---------------------------------------------------------------------------

void XlsxWorkbookSerializer::Save(
    WorkbookModel& model,
    std::vector<std::uint8_t>& stream,
    const SaveOptions& options)
{
    if (options.GetSaveFormat() != SaveFormat::Xlsx) {
        throw UnsupportedFeatureException("Only XLSX save is supported.");
    }

    if (model.GetWorksheets().empty()) {
        throw WorkbookSaveException("A workbook must contain at least one worksheet.");
    }

    SharedStringRepository sharedStrings;
    auto stylesheet = XlsxWorkbookStyles::BuildStylesheet(model);
    auto corePropertiesDocument =
        XlsxDocumentProperties::BuildCorePropertiesDocument(model);
    auto extendedPropertiesDocument =
        XlsxDocumentProperties::BuildExtendedPropertiesDocument(model);

    // Pre-register shared strings in deterministic (sheetIndex, sorted CellAddress) order
    // so <sst> indices and total reference count are stable across runs.
    if (options.GetUseSharedStrings()) {
        for (const auto& worksheetPtr : model.GetWorksheets()) {
            const auto orderedCells = XlsxWorkbookTables::CollectEffectiveCells(
                *worksheetPtr, model.GetDefaultStyle());
            for (const auto& entry : orderedCells) {
                const CellRecord& record = entry.second;
                if (record.GetFormula().empty() &&
                    record.GetKind() == CellValueKind::String &&
                    record.GetValue().IsString()) {
                    sharedStrings.Intern(record.GetValue().AsString());
                }
            }
        }
    }

    const bool hasSharedStrings = !sharedStrings.GetValues().empty();
    const bool hasCoreProperties = !corePropertiesDocument.IsNull();
    const bool hasExtendedProperties = !extendedPropertiesDocument.IsNull();

    const WorkbookSavePlan plan = WorkbookSavePlan::Build(
        model, hasSharedStrings, hasCoreProperties, hasExtendedProperties);
    plan.Validate();

    ZipArchive archive;

    XlsxWorkbookSerializerCommon::WriteXmlEntry(
        archive, "[Content_Types].xml", plan.BuildContentTypesDocument());

    XlsxWorkbookSerializerCommon::WriteXmlEntry(
        archive, "_rels/.rels", plan.BuildRootRelationshipsDocument());

    XlsxWorkbookSerializerCommon::WriteXmlEntry(
        archive, "xl/workbook.xml",
        XlsxWorkbookSerializerCommon::BuildWorkbook(model, plan.externalLinkBaseRId));

    XlsxWorkbookSerializerCommon::WriteXmlEntry(
        archive, "xl/_rels/workbook.xml.rels",
        plan.BuildWorkbookRelationshipsDocument());

    if (plan.hasTheme) {
        XlsxWorkbookSerializerCommon::WriteUtf8Entry(
            archive, "xl/theme/theme1.xml", model.GetRawThemeXml());
    }

    const auto& externalLinks = model.GetExternalLinks();
    for (std::size_t e = 0; e < externalLinks.size(); ++e) {
        const std::string extNum = std::to_string(e + 1);
        XlsxWorkbookSerializerCommon::WriteUtf8Entry(
            archive,
            "xl/externalLinks/externalLink" + extNum + ".xml",
            externalLinks[e].GetRawXml());
        if (!externalLinks[e].GetRawRelsXml().empty()) {
            XlsxWorkbookSerializerCommon::WriteUtf8Entry(
                archive,
                "xl/externalLinks/_rels/externalLink" + extNum + ".xml.rels",
                externalLinks[e].GetRawRelsXml());
        }
    }

    for (std::size_t i = 0; i < model.GetWorksheets().size(); ++i) {
        auto& worksheet = *model.GetWorksheets()[i];
        const auto& wsPlan = plan.worksheets[i];

        const auto& listObjects = worksheet.GetListObjects();
        for (std::size_t t = 0; t < listObjects.size(); ++t) {
            const int globalTableNumber = wsPlan.tableFileOffset + static_cast<int>(t) + 1;
            XlsxWorkbookSerializerCommon::WriteXmlEntry(
                archive,
                wsPlan.tablePartPaths[t],
                XlsxWorkbookTables::BuildTableDocument(*listObjects[t], globalTableNumber));
        }

        if (wsPlan.drawingNumber > 0) {
            XlsxWorkbookSerializerCommon::WriteXmlEntry(
                archive,
                wsPlan.drawingPartPath,
                XlsxWorkbookPictures::BuildDrawingDocument(worksheet));

            const auto& pictures = worksheet.GetPictures();
            for (std::size_t p = 0; p < pictures.size(); ++p) {
                archive.AddEntry(wsPlan.mediaPartPaths[p], pictures[p]->GetImageData());
            }

            const auto& shapeImages = worksheet.GetShapeImages();
            for (std::size_t s = 0; s < shapeImages.size(); ++s) {
                archive.AddEntry(
                    wsPlan.mediaPartPaths[pictures.size() + s],
                    shapeImages[s]->GetImageData());
            }

            auto drawingRels = plan.BuildDrawingRelationshipsDocument(i);
            if (!drawingRels.IsNull()) {
                XlsxWorkbookSerializerCommon::WriteXmlEntry(
                    archive, wsPlan.drawingRelsPath, drawingRels);
            }

            for (std::size_t c = 0; c < wsPlan.charts.size(); ++c) {
                const auto& plannedChart = wsPlan.charts[c];
                const auto& chartModel = plannedChart.isPreserved
                    ? *worksheet.GetPreservedCharts()[plannedChart.sourceIndex]
                    : *worksheet.GetCharts()[plannedChart.sourceIndex];

                XlsxWorkbookSerializerCommon::WriteUtf8Entry(
                    archive,
                    plannedChart.chartPartPath,
                    XlsxWorkbookPictures::NormalizeChartXmlForSave(chartModel.GetRawChartXml()));

                for (const auto& comp : plannedChart.companions) {
                    const auto& srcCompanion = chartModel.GetCompanionFiles()[comp.companionIndex];
                    if (srcCompanion.HasBinaryContent()) {
                        archive.AddEntry(comp.archivePath, srcCompanion.GetBinaryContent());
                    } else {
                        XlsxWorkbookSerializerCommon::WriteUtf8Entry(
                            archive, comp.archivePath, srcCompanion.GetRawContent());
                    }
                }

                auto chartRels = plan.BuildChartRelationshipsDocument(i, c);
                if (!chartRels.IsNull()) {
                    XlsxWorkbookSerializerCommon::WriteXmlEntry(
                        archive, plannedChart.chartRelsPath, chartRels);
                }
            }
        }

        if (wsPlan.commentFileNumber > 0) {
            XlsxWorkbookSerializerCommon::WriteXmlEntry(
                archive,
                wsPlan.commentsPartPath,
                XlsxWorkbookComments::BuildCommentsDocument(worksheet));
            XlsxWorkbookComments::WriteVmlDrawing(
                archive, worksheet, wsPlan.vmlDrawingPartPath);
        }

        XlsxWorkbookSerializerCommon::WriteXmlEntry(
            archive,
            wsPlan.partPath,
            XlsxWorkbookWorksheetWriter::BuildWorksheet(
                worksheet, model.GetDefaultStyle(),
                model.GetSettings().GetDateSystem(),
                sharedStrings, options, stylesheet, &wsPlan));

        auto worksheetRels = plan.BuildWorksheetRelationshipsDocument(i);
        if (!worksheetRels.IsNull()) {
            XlsxWorkbookSerializerCommon::WriteXmlEntry(
                archive, wsPlan.relsPath, worksheetRels);
        }
    }

    if (plan.hasSharedStrings) {
        XlsxWorkbookSerializerCommon::WriteXmlEntry(
            archive, "xl/sharedStrings.xml",
            XlsxWorkbookSerializerCommon::BuildSharedStrings(sharedStrings));
    }

    // Always emit xl/styles.xml (v26.7.0 behavior).
    XlsxWorkbookSerializerCommon::WriteXmlEntry(
        archive, "xl/styles.xml", stylesheet.GetDocument());

    if (plan.hasCoreProperties) {
        XlsxWorkbookSerializerCommon::WriteXmlEntry(
            archive, "docProps/core.xml", corePropertiesDocument);
    }

    if (plan.hasExtendedProperties) {
        XlsxWorkbookSerializerCommon::WriteXmlEntry(
            archive, "docProps/app.xml", extendedPropertiesDocument);
    }

    stream = archive.ToZipBytes();
}

// ---------------------------------------------------------------------------
// XlsxWorkbookSerializer::Load
// ---------------------------------------------------------------------------

WorkbookModel XlsxWorkbookSerializer::Load(
    const std::vector<std::uint8_t>& stream,
    const LoadOptions& options,
    LoadDiagnostics& diagnostics)
{
    try {
        auto archive = ZipArchive::FromZipBytes(stream);

        auto workbookEntry =
            XlsxWorkbookArchiveHelpers::GetEntry(archive, "/xl/workbook.xml");
        if (workbookEntry.IsNull()) {
            throw InvalidFileFormatException(
                "The package does not contain /xl/workbook.xml.");
        }

        auto workbookDocument =
            XlsxWorkbookArchiveHelpers::LoadDocument(workbookEntry);
        auto workbookPackageRels =
            XlsxWorkbookArchiveHelpers::LoadPackageRelationships(
                archive, "/xl/_rels/workbook.xml.rels", "/xl/workbook.xml");
        std::unordered_map<std::string, std::string> workbookRelationships;
        workbookRelationships.reserve(workbookPackageRels.size());
        for (const auto& rel : workbookPackageRels) {
            workbookRelationships[rel.id] =
                rel.resolvedPartUri.empty() ? rel.target : rel.resolvedPartUri;
        }

        auto sharedStrings =
            XlsxWorkbookArchiveHelpers::LoadSharedStrings(
                archive, workbookPackageRels, options, diagnostics);
        auto stylesheet =
            XlsxWorkbookStyles::LoadStylesheet(
                archive, workbookPackageRels, options, diagnostics);

        WorkbookModel workbookModel;
        workbookModel.GetWorksheets().clear();
        workbookModel.SetDefaultStyle(stylesheet.GetDefaultCellStyle());

        const auto& workbookRoot = workbookDocument.GetRoot();
        if (workbookRoot.IsNull()) {
            throw InvalidFileFormatException("The workbook XML is empty.");
        }

        auto worksheetDefinedNames =
            XlsxWorkbookPageSetup::LoadWorksheetDefinedNames(
                workbookRoot, diagnostics, options);

        auto sheets = workbookRoot.GetElement(MainNs + "sheets");
        if (sheets.IsNull()) {
            throw InvalidFileFormatException(
                "The workbook XML does not contain a sheets element.");
        }

        auto sheetElements = sheets.GetElements(MainNs + "sheet");
        if (sheetElements.empty()) {
            throw InvalidFileFormatException(
                "The workbook XML does not contain any worksheets.");
        }

        XlsxWorkbookProperties::LoadWorkbookMetadata(
            workbookRoot, workbookModel,
            static_cast<int>(sheetElements.size()), diagnostics, options);
        XlsxDocumentProperties::LoadDocumentProperties(
            archive, workbookModel, diagnostics, options);
        XlsxWorkbookDefinedNames::LoadWorkbookDefinedNames(
            workbookRoot, workbookModel,
            static_cast<int>(sheetElements.size()), diagnostics, options);
        workbookModel.SetRawThemeXml(LoadRawTheme(archive, workbookPackageRels));
        LoadExternalLinks(archive, workbookRoot, workbookRelationships, workbookModel);

        workbookModel.SetActiveSheetIndex(
            workbookModel.GetActiveSheetIndex() <
                    static_cast<int>(sheetElements.size())
                ? workbookModel.GetActiveSheetIndex()
                : 0);

        for (std::size_t index = 0; index < sheetElements.size(); ++index) {
            const auto& sheetElement = sheetElements[index];

            auto nameAttr = sheetElement.GetAttribute("name");
            std::string sheetName =
                nameAttr.IsNull() ? std::string() : nameAttr.GetValue();
            if (IsNullOrWhiteSpace(sheetName)) {
                sheetName = "Sheet" + std::to_string(index + 1);
            }

            std::string resolvedSheetName = sheetName;

            auto relIdAttr = sheetElement.GetAttribute(RelationshipNs + "id");
            if (relIdAttr.IsNull()) {
                relIdAttr = sheetElement.GetAttribute("id");
            }
            std::string relationshipId =
                relIdAttr.IsNull() ? std::string() : relIdAttr.GetValue();

            auto worksheetUri = XlsxWorkbookArchiveHelpers::ResolveWorksheetUri(
                static_cast<int>(index), relationshipId, workbookRelationships,
                archive, diagnostics, resolvedSheetName, options);

            auto worksheetEntry =
                XlsxWorkbookArchiveHelpers::GetEntry(archive, worksheetUri);
            if (worksheetEntry.IsNull()) {
                throw InvalidFileFormatException(
                    "Worksheet part '" + worksheetUri + "' was not found.");
            }

            auto worksheetHyperlinkTargets =
                XlsxWorkbookHyperlinks::LoadWorksheetHyperlinkTargets(
                    archive, worksheetUri);

            WorksheetDefinedNamesState definedNamesState;
            auto dnsIt = worksheetDefinedNames.find(static_cast<int>(index));
            if (dnsIt != worksheetDefinedNames.end()) {
                definedNamesState = dnsIt->second;
            }

            auto worksheetModel = XlsxWorkbookWorksheetLoader::LoadWorksheet(
                resolvedSheetName,
                XlsxWorkbookArchiveHelpers::LoadDocument(worksheetEntry),
                worksheetHyperlinkTargets,
                workbookModel.GetSettings().GetDateSystem(),
                sharedStrings, stylesheet, diagnostics, options,
                definedNamesState, &archive, worksheetUri);

            auto stateAttr = sheetElement.GetAttribute("state");
            std::string state =
                stateAttr.IsNull() ? std::string() : stateAttr.GetValue();
            if (state == "hidden") {
                worksheetModel.SetVisibility(SheetVisibility::Hidden);
            } else if (state == "veryHidden") {
                worksheetModel.SetVisibility(SheetVisibility::VeryHidden);
            } else {
                worksheetModel.SetVisibility(SheetVisibility::Visible);
            }

            workbookModel.GetWorksheets().push_back(
                std::make_shared<WorksheetModel>(std::move(worksheetModel)));
        }

        return workbookModel;
    } catch (const CellsException&) {
        throw;
    } catch (const std::exception& ex) {
        throw InvalidFileFormatException(
            "The workbook is not a valid XLSX zip package.", ex);
    }
}

}}  // namespace Aspose::Cells_FOSS
