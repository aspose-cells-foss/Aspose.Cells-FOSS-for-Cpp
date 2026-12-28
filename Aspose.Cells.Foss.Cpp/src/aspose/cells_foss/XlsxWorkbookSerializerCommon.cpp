#include "aspose/cells_foss/XlsxWorkbookSerializerCommon.h"

#include "aspose/cells_foss/XlsxWorkbookDefinedNames.h"
#include "aspose/cells_foss/XlsxWorkbookProperties.h"
#include "aspose/cells_foss/XlsxWorkbookStyles.h"
#include "aspose/cells_foss/XlsxWorkbookWorksheetWriter.h"
#include "aspose/cells_foss/ZipArchive.h"
#include "aspose/cells_foss/core/CellAddress.h"
#include "aspose/cells_foss/core/CellRecord.h"
#include "aspose/cells_foss/core/CellValueKind.h"
#include "aspose/cells_foss/core/ColumnRangeModel.h"
#include "aspose/cells_foss/core/DateSystem.h"
#include "aspose/cells_foss/core/MergeRegion.h"
#include "aspose/cells_foss/core/RowModel.h"
#include "aspose/cells_foss/core/SharedStringRepository.h"
#include "aspose/cells_foss/core/SheetVisibility.h"
#include "aspose/cells_foss/core/WorkbookModel.h"
#include "aspose/cells_foss/core/WorksheetModel.h"

#include <cctype>
#include <memory>
#include <string>
#include <utility>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

// ---------------------------------------------------------------------------
// Local type aliases
// ---------------------------------------------------------------------------

using Attrs = std::vector<std::pair<std::string, std::string>>;
using Children = std::vector<XmlElement>;

using Core::CellAddress;
using Core::CellRecord;
using Core::CellValueKind;
using Core::ColumnRangeModel;
using Core::DateSystem;
using Core::MergeRegion;
using Core::RowModel;
using Core::SharedStringRepository;
using Core::SheetVisibility;
using Core::StyleValue;
using Core::WorkbookModel;
using Core::WorksheetModel;

// ---------------------------------------------------------------------------
// Anonymous helpers
// ---------------------------------------------------------------------------

namespace {

/// Creates a text node (not a named element, just raw text content).
XmlElement MakeTextNode(std::string text)
{
    auto node = std::make_shared<XmlNodeData>();
    node->isTextNode = true;
    node->text = std::move(text);
    return XmlElement::MakeElement(std::move(node));
}

}  // anonymous namespace

// ---------------------------------------------------------------------------
// ShouldPersistCell
// ---------------------------------------------------------------------------

bool XlsxWorkbookSerializerCommon::ShouldPersistCell(
    const StyleValue& workbookDefaultStyle,
    const CellRecord& record)
{
    return record.GetIsExplicitlyStored()
        || !record.GetFormula().empty()
        || !record.GetValue().IsEmpty()
        || record.GetKind() != CellValueKind::Blank
        || !XlsxWorkbookStyles::StylesEqual(record.GetStyle(), workbookDefaultStyle);
}

// ---------------------------------------------------------------------------
// WriteXmlEntry
// ---------------------------------------------------------------------------

void XlsxWorkbookSerializerCommon::WriteXmlEntry(
    ZipArchive& archive,
    std::string_view path,
    const XmlDocument& document)
{
    archive.AddEntry(path, document.SaveToUtf8());
}

void XlsxWorkbookSerializerCommon::WriteUtf8Entry(
    ZipArchive& archive,
    std::string_view path,
    std::string_view utf8Content)
{
    std::vector<std::uint8_t> bytes(utf8Content.begin(), utf8Content.end());
    archive.AddEntry(path, std::move(bytes));
}

// ---------------------------------------------------------------------------
// BuildContentTypes
// ---------------------------------------------------------------------------

XmlDocument XlsxWorkbookSerializerCommon::BuildContentTypes(
    const WorkbookModel& model,
    bool hasSharedStrings,
    bool hasDateStyles,
    bool hasCoreProperties,
    bool hasExtendedProperties)
{
    auto root = XmlElement::MakeElement(
        ContentTypeNs + "Types",
        Attrs{},
        Children{
            XmlElement::MakeElement(ContentTypeNs + "Default",
                Attrs{{"Extension", "rels"},
                      {"ContentType", "application/vnd.openxmlformats-package.relationships+xml"}},
                Children{}),
            XmlElement::MakeElement(ContentTypeNs + "Default",
                Attrs{{"Extension", "xml"},
                      {"ContentType", "application/xml"}},
                Children{}),
            XmlElement::MakeElement(ContentTypeNs + "Override",
                Attrs{{"PartName", "/xl/workbook.xml"},
                      {"ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"}},
                Children{})
        });

    if (hasCoreProperties) {
        root.AddChild(XmlElement::MakeElement(
            ContentTypeNs + "Override",
            Attrs{{"PartName", "/docProps/core.xml"},
                  {"ContentType", "application/vnd.openxmlformats-package.core-properties+xml"}},
            Children{}));
    }

    if (hasExtendedProperties) {
        root.AddChild(XmlElement::MakeElement(
            ContentTypeNs + "Override",
            Attrs{{"PartName", "/docProps/app.xml"},
                  {"ContentType", "application/vnd.openxmlformats-officedocument.extended-properties+xml"}},
            Children{}));
    }

    const auto& worksheets = model.GetWorksheets();
    for (std::size_t index = 0; index < worksheets.size(); ++index) {
        root.AddChild(XmlElement::MakeElement(
            ContentTypeNs + "Override",
            Attrs{{"PartName", "/xl/worksheets/sheet" + std::to_string(index + 1) + ".xml"},
                  {"ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"}},
            Children{}));
    }

    if (hasSharedStrings) {
        root.AddChild(XmlElement::MakeElement(
            ContentTypeNs + "Override",
            Attrs{{"PartName", "/xl/sharedStrings.xml"},
                  {"ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"}},
            Children{}));
    }

    if (hasDateStyles) {
        root.AddChild(XmlElement::MakeElement(
            ContentTypeNs + "Override",
            Attrs{{"PartName", "/xl/styles.xml"},
                  {"ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"}},
            Children{}));
    }

    if (!model.GetRawThemeXml().empty()) {
        root.AddChild(XmlElement::MakeElement(
            ContentTypeNs + "Override",
            Attrs{{"PartName", "/xl/theme/theme1.xml"},
                  {"ContentType", ThemeContentType}},
            Children{}));
    }

    for (std::size_t i = 0; i < model.GetExternalLinks().size(); ++i) {
        root.AddChild(XmlElement::MakeElement(
            ContentTypeNs + "Override",
            Attrs{{"PartName", "/xl/externalLinks/externalLink" + std::to_string(i + 1) + ".xml"},
                  {"ContentType", ExternalLinkContentType}},
            Children{}));
    }

    return XmlDocument::Build(root);
}

// ---------------------------------------------------------------------------
// BuildRootRelationships
// ---------------------------------------------------------------------------

XmlDocument XlsxWorkbookSerializerCommon::BuildRootRelationships(
    bool hasCoreProperties,
    bool hasExtendedProperties)
{
    auto relationships = XmlElement::MakeElement(
        PackageRelationshipNs + "Relationships",
        Attrs{},
        Children{XmlElement::MakeElement(
            PackageRelationshipNs + "Relationship",
            Attrs{{"Id", "rId1"},
                  {"Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"},
                  {"Target", "xl/workbook.xml"}},
            Children{})});

    int relationshipId = 2;
    if (hasCoreProperties) {
        relationships.AddChild(XmlElement::MakeElement(
            PackageRelationshipNs + "Relationship",
            Attrs{{"Id", "rId" + std::to_string(relationshipId)},
                  {"Type", CorePropertiesRelationshipType},
                  {"Target", "docProps/core.xml"}},
            Children{}));
        ++relationshipId;
    }

    if (hasExtendedProperties) {
        relationships.AddChild(XmlElement::MakeElement(
            PackageRelationshipNs + "Relationship",
            Attrs{{"Id", "rId" + std::to_string(relationshipId)},
                  {"Type", ExtendedPropertiesRelationshipType},
                  {"Target", "docProps/app.xml"}},
            Children{}));
    }

    return XmlDocument::Build(relationships);
}

// ---------------------------------------------------------------------------
// BuildWorkbook
// ---------------------------------------------------------------------------

XmlDocument XlsxWorkbookSerializerCommon::BuildWorkbook(
    const WorkbookModel& model)
{
    const int externalLinkBaseRId =
        static_cast<int>(model.GetWorksheets().size())
        + 1 /*styles*/
        + (!model.GetRawThemeXml().empty() ? 1 : 0)
        + 1;
    return BuildWorkbook(model, externalLinkBaseRId);
}

XmlDocument XlsxWorkbookSerializerCommon::BuildWorkbook(
    const WorkbookModel& model,
    int externalLinkBaseRId)
{
    auto workbook = XmlElement::MakeElement(
        MainNs + "workbook",
        Attrs{{"xmlns:r", RelationshipNs.GetUri()}},
        Children{});

    auto workbookProperties = XlsxWorkbookProperties::BuildWorkbookPropertiesElement(model);
    if (!workbookProperties.IsNull()) {
        workbook.AddChild(std::move(workbookProperties));
    }

    auto workbookProtection = XlsxWorkbookProperties::BuildWorkbookProtectionElement(model);
    if (!workbookProtection.IsNull()) {
        workbook.AddChild(std::move(workbookProtection));
    }

    auto bookViews = XlsxWorkbookProperties::BuildBookViewsElement(model);
    if (!bookViews.IsNull()) {
        workbook.AddChild(std::move(bookViews));
    }

    auto sheets = XmlElement::MakeElement(MainNs + "sheets", Attrs{}, Children{});
    const auto& worksheets = model.GetWorksheets();
    for (std::size_t index = 0; index < worksheets.size(); ++index) {
        const auto& ws = *worksheets[index];
        auto sheet = XmlElement::MakeElement(
            MainNs + "sheet",
            Attrs{{"name", ws.GetName()},
                  {"sheetId", std::to_string(index + 1)},
                  {"r:id", "rId" + std::to_string(index + 1)}},
            Children{});

        if (ws.GetVisibility() == SheetVisibility::Hidden) {
            sheet.SetAttribute("state", "hidden");
        } else if (ws.GetVisibility() == SheetVisibility::VeryHidden) {
            sheet.SetAttribute("state", "veryHidden");
        }

        sheets.AddChild(std::move(sheet));
    }

    workbook.AddChild(std::move(sheets));

    if (!model.GetExternalLinks().empty()) {
        auto externalReferences = XmlElement::MakeElement(
            MainNs + "externalReferences", Attrs{}, Children{});
        for (std::size_t i = 0; i < model.GetExternalLinks().size(); ++i) {
            externalReferences.AddChild(XmlElement::MakeElement(
                MainNs + "externalReference",
                Attrs{{"r:id", "rId" + std::to_string(externalLinkBaseRId + static_cast<int>(i))}},
                Children{}));
        }
        workbook.AddChild(std::move(externalReferences));
    }

    auto definedNames = XlsxWorkbookDefinedNames::BuildDefinedNames(model);
    if (!definedNames.IsNull()) {
        workbook.AddChild(std::move(definedNames));
    }

    auto calculationProperties = XlsxWorkbookProperties::BuildCalculationPropertiesElement(model);
    if (!calculationProperties.IsNull()) {
        workbook.AddChild(std::move(calculationProperties));
    }

    return XmlDocument::Build(workbook);
}

// ---------------------------------------------------------------------------
// BuildWorkbookRelationships
// ---------------------------------------------------------------------------

XmlDocument XlsxWorkbookSerializerCommon::BuildWorkbookRelationships(
    const WorkbookModel& model,
    bool hasSharedStrings,
    bool hasDateStyles)
{
    auto relationships = XmlElement::MakeElement(
        PackageRelationshipNs + "Relationships", Attrs{}, Children{});
    int relationshipId = 1;

    const auto& worksheets = model.GetWorksheets();
    for (std::size_t index = 0; index < worksheets.size(); ++index) {
        relationships.AddChild(XmlElement::MakeElement(
            PackageRelationshipNs + "Relationship",
            Attrs{{"Id", "rId" + std::to_string(relationshipId++)},
                  {"Type", WorksheetRelationshipType},
                  {"Target", "worksheets/sheet" + std::to_string(index + 1) + ".xml"}},
            Children{}));
    }

    if (hasSharedStrings) {
        relationships.AddChild(XmlElement::MakeElement(
            PackageRelationshipNs + "Relationship",
            Attrs{{"Id", "rId" + std::to_string(relationshipId++)},
                  {"Type", SharedStringsRelationshipType},
                  {"Target", "sharedStrings.xml"}},
            Children{}));
    }

    if (hasDateStyles) {
        relationships.AddChild(XmlElement::MakeElement(
            PackageRelationshipNs + "Relationship",
            Attrs{{"Id", "rId" + std::to_string(relationshipId++)},
                  {"Type", StylesRelationshipType},
                  {"Target", "styles.xml"}},
            Children{}));
    }

    if (!model.GetRawThemeXml().empty()) {
        relationships.AddChild(XmlElement::MakeElement(
            PackageRelationshipNs + "Relationship",
            Attrs{{"Id", "rId" + std::to_string(relationshipId++)},
                  {"Type", ThemeRelationshipType},
                  {"Target", "theme/theme1.xml"}},
            Children{}));
    }

    for (std::size_t i = 0; i < model.GetExternalLinks().size(); ++i) {
        relationships.AddChild(XmlElement::MakeElement(
            PackageRelationshipNs + "Relationship",
            Attrs{{"Id", "rId" + std::to_string(relationshipId++)},
                  {"Type", ExternalLinkRelationshipType},
                  {"Target", "externalLinks/externalLink" + std::to_string(i + 1) + ".xml"}},
            Children{}));
    }

    return XmlDocument::Build(relationships);
}

// ---------------------------------------------------------------------------
// BuildWorksheet
// ---------------------------------------------------------------------------

XmlDocument XlsxWorkbookSerializerCommon::BuildWorksheet(
    WorksheetModel& worksheet,
    const StyleValue& workbookDefaultStyle,
    DateSystem dateSystem,
    SharedStringRepository& sharedStrings,
    const SaveOptions& options,
    StylesheetSaveContext& stylesheet)
{
    return XlsxWorkbookWorksheetWriter::BuildWorksheet(
        worksheet, workbookDefaultStyle, dateSystem, sharedStrings, options, stylesheet);
}

// ---------------------------------------------------------------------------
// BuildSharedStrings
// ---------------------------------------------------------------------------

XmlDocument XlsxWorkbookSerializerCommon::BuildSharedStrings(
    const SharedStringRepository& sharedStrings)
{
    const auto& values = sharedStrings.GetValues();
    const std::size_t uniqueCount = values.size();
    const std::size_t totalCount = sharedStrings.GetTotalCount() >= uniqueCount
        ? sharedStrings.GetTotalCount()
        : uniqueCount;
    auto root = XmlElement::MakeElement(
        MainNs + "sst",
        Attrs{{"count", std::to_string(totalCount)},
              {"uniqueCount", std::to_string(uniqueCount)}},
        Children{});

    for (const auto& value : values) {
        root.AddChild(XmlElement::MakeElement(
            MainNs + "si", Attrs{},
            Children{CreateTextElement(value)}));
    }

    return XmlDocument::Build(root);
}

// ---------------------------------------------------------------------------
// BuildMinimalStylesheet
// ---------------------------------------------------------------------------

XmlDocument XlsxWorkbookSerializerCommon::BuildMinimalStylesheet()
{
    auto stylesheet = XmlElement::MakeElement(
        MainNs + "styleSheet",
        Attrs{},
        Children{
            // fonts
            XmlElement::MakeElement(MainNs + "fonts",
                Attrs{{"count", "1"}},
                Children{XmlElement::MakeElement(MainNs + "font", Attrs{},
                    Children{
                        XmlElement::MakeElement(MainNs + "sz", Attrs{{"val", "11"}}, Children{}),
                        XmlElement::MakeElement(MainNs + "name", Attrs{{"val", "Calibri"}}, Children{})
                    })}),
            // fills
            XmlElement::MakeElement(MainNs + "fills",
                Attrs{{"count", "2"}},
                Children{
                    XmlElement::MakeElement(MainNs + "fill", Attrs{},
                        Children{XmlElement::MakeElement(MainNs + "patternFill",
                            Attrs{{"patternType", "none"}}, Children{})}),
                    XmlElement::MakeElement(MainNs + "fill", Attrs{},
                        Children{XmlElement::MakeElement(MainNs + "patternFill",
                            Attrs{{"patternType", "gray125"}}, Children{})})
                }),
            // borders
            XmlElement::MakeElement(MainNs + "borders",
                Attrs{{"count", "1"}},
                Children{XmlElement::MakeElement(MainNs + "border", Attrs{},
                    Children{
                        XmlElement::MakeElement(MainNs + "left", Attrs{}, Children{}),
                        XmlElement::MakeElement(MainNs + "right", Attrs{}, Children{}),
                        XmlElement::MakeElement(MainNs + "top", Attrs{}, Children{}),
                        XmlElement::MakeElement(MainNs + "bottom", Attrs{}, Children{}),
                        XmlElement::MakeElement(MainNs + "diagonal", Attrs{}, Children{})
                    })}),
            // cellStyleXfs
            XmlElement::MakeElement(MainNs + "cellStyleXfs",
                Attrs{{"count", "1"}},
                Children{XmlElement::MakeElement(MainNs + "xf",
                    Attrs{{"numFmtId", "0"}, {"fontId", "0"}, {"fillId", "0"}, {"borderId", "0"}},
                    Children{})}),
            // cellXfs
            XmlElement::MakeElement(MainNs + "cellXfs",
                Attrs{{"count", "2"}},
                Children{
                    XmlElement::MakeElement(MainNs + "xf",
                        Attrs{{"numFmtId", "0"}, {"fontId", "0"}, {"fillId", "0"},
                              {"borderId", "0"}, {"xfId", "0"}},
                        Children{}),
                    XmlElement::MakeElement(MainNs + "xf",
                        Attrs{{"numFmtId", "14"}, {"fontId", "0"}, {"fillId", "0"},
                              {"borderId", "0"}, {"xfId", "0"}, {"applyNumberFormat", "1"}},
                        Children{})
                }),
            // cellStyles
            XmlElement::MakeElement(MainNs + "cellStyles",
                Attrs{{"count", "1"}},
                Children{XmlElement::MakeElement(MainNs + "cellStyle",
                    Attrs{{"name", "Normal"}, {"xfId", "0"}, {"builtinId", "0"}},
                    Children{})})
        });

    return XmlDocument::Build(stylesheet);
}

// ---------------------------------------------------------------------------
// BuildRowElement
// ---------------------------------------------------------------------------

XmlElement XlsxWorkbookSerializerCommon::BuildRowElement(
    int rowIndex,
    const RowModel& rowModel,
    const std::vector<std::pair<CellAddress, CellRecord>>& rowCells,
    DateSystem dateSystem,
    SharedStringRepository& sharedStrings,
    const SaveOptions& options,
    StylesheetSaveContext& stylesheet)
{
    return XlsxWorkbookWorksheetWriter::BuildRowElement(
        rowIndex, rowModel, rowCells, dateSystem, sharedStrings, options, stylesheet);
}

// ---------------------------------------------------------------------------
// BuildColumnElement
// ---------------------------------------------------------------------------

XmlElement XlsxWorkbookSerializerCommon::BuildColumnElement(
    const ColumnRangeModel& column)
{
    return XlsxWorkbookWorksheetWriter::BuildColumnElement(column);
}

// ---------------------------------------------------------------------------
// BuildCell
// ---------------------------------------------------------------------------

XmlElement XlsxWorkbookSerializerCommon::BuildCell(
    const CellAddress& address,
    const CellRecord& record,
    DateSystem dateSystem,
    SharedStringRepository& sharedStrings,
    const SaveOptions& options,
    StylesheetSaveContext& stylesheet)
{
    return XlsxWorkbookWorksheetWriter::BuildCell(
        address, record, dateSystem, sharedStrings, options, stylesheet);
}

// ---------------------------------------------------------------------------
// CreateTextElement
// ---------------------------------------------------------------------------

XmlElement XlsxWorkbookSerializerCommon::CreateTextElement(
    std::string_view value)
{
    auto text = XmlElement::MakeElement(MainNs + "t");
    text.AddChild(MakeTextNode(std::string(value)));
    if (NeedsPreserveWhitespace(value)) {
        text.SetAttribute("xml:space", "preserve");
    }
    return text;
}

// ---------------------------------------------------------------------------
// HasRowMetadata
// ---------------------------------------------------------------------------

bool XlsxWorkbookSerializerCommon::HasRowMetadata(const RowModel& rowModel)
{
    return XlsxWorkbookWorksheetWriter::HasRowMetadata(rowModel);
}

// ---------------------------------------------------------------------------
// HasColumnMetadata
// ---------------------------------------------------------------------------

bool XlsxWorkbookSerializerCommon::HasColumnMetadata(
    const ColumnRangeModel& column)
{
    return XlsxWorkbookWorksheetWriter::HasColumnMetadata(column);
}

// ---------------------------------------------------------------------------
// NeedsPreserveWhitespace
// ---------------------------------------------------------------------------

bool XlsxWorkbookSerializerCommon::NeedsPreserveWhitespace(
    std::string_view value)
{
    if (value.empty()) {
        return false;
    }
    return std::isspace(static_cast<unsigned char>(value.front()))
        || std::isspace(static_cast<unsigned char>(value.back()))
        || value.find('\n') != std::string_view::npos
        || value.find('\r') != std::string_view::npos
        || value.find('\t') != std::string_view::npos;
}

// ---------------------------------------------------------------------------
// GetWorksheetRowIndexes
// ---------------------------------------------------------------------------

std::vector<int> XlsxWorkbookSerializerCommon::GetWorksheetRowIndexes(
    const std::vector<std::pair<CellAddress, CellRecord>>& persistedCells,
    const std::unordered_map<int, RowModel>& rows)
{
    return XlsxWorkbookWorksheetWriter::GetWorksheetRowIndexes(persistedCells, rows);
}

// ---------------------------------------------------------------------------
// NormalizeColumnRanges
// ---------------------------------------------------------------------------

std::vector<ColumnRangeModel> XlsxWorkbookSerializerCommon::NormalizeColumnRanges(
    const std::vector<ColumnRangeModel>& columns)
{
    return XlsxWorkbookWorksheetWriter::NormalizeColumnRanges(columns);
}

// ---------------------------------------------------------------------------
// ColumnMetadataEqual
// ---------------------------------------------------------------------------

bool XlsxWorkbookSerializerCommon::ColumnMetadataEqual(
    const ColumnRangeModel& left,
    const ColumnRangeModel& right)
{
    return XlsxWorkbookWorksheetWriter::ColumnMetadataEqual(left, right);
}

// ---------------------------------------------------------------------------
// CalculateDimensionReference
// ---------------------------------------------------------------------------

std::string XlsxWorkbookSerializerCommon::CalculateDimensionReference(
    const std::vector<std::pair<CellAddress, CellRecord>>& persistedCells,
    const std::vector<MergeRegion>& mergeRegions)
{
    return XlsxWorkbookWorksheetWriter::CalculateDimensionReference(
        persistedCells, mergeRegions);
}

// ---------------------------------------------------------------------------
// ToRangeReference
// ---------------------------------------------------------------------------

std::string XlsxWorkbookSerializerCommon::ToRangeReference(
    const MergeRegion& region)
{
    const auto first = CellAddress(region.GetFirstRow(), region.GetFirstColumn()).ToString();
    const auto last = CellAddress(region.GetFirstRow() + region.GetTotalRows() - 1,
                                  region.GetFirstColumn() + region.GetTotalColumns() - 1).ToString();
    return first == last ? first : first + ":" + last;
}

// ---------------------------------------------------------------------------
// TryParseMergeReference
// ---------------------------------------------------------------------------

bool XlsxWorkbookSerializerCommon::TryParseMergeReference(
    std::string_view mergeReference,
    MergeRegion& region)
{
    // Check for all-whitespace input (matches C# IsNullOrWhiteSpace).
    bool allWhitespace = true;
    for (char ch : mergeReference) {
        if (!std::isspace(static_cast<unsigned char>(ch))) {
            allWhitespace = false;
            break;
        }
    }
    if (allWhitespace) {
        return false;
    }

    // Find the colon separator.
    const auto colonPos = mergeReference.find(':');
    if (colonPos == std::string_view::npos) {
        // Single cell reference.
        CellAddress single;
        if (!TryParseCellReference(mergeReference, single)) {
            return false;
        }
        region = MergeRegion(single.GetRowIndex(), single.GetColumnIndex(), 1, 1);
        return true;
    }

    // Two-part range reference.
    const auto firstPart = mergeReference.substr(0, colonPos);
    const auto lastPart = mergeReference.substr(colonPos + 1);

    CellAddress first, last;
    if (!TryParseCellReference(firstPart, first) ||
        !TryParseCellReference(lastPart, last) ||
        last.GetRowIndex() < first.GetRowIndex() ||
        last.GetColumnIndex() < first.GetColumnIndex()) {
        return false;
    }

    region = MergeRegion(first.GetRowIndex(), first.GetColumnIndex(),
                         last.GetRowIndex() - first.GetRowIndex() + 1,
                         last.GetColumnIndex() - first.GetColumnIndex() + 1);
    return true;
}

// ---------------------------------------------------------------------------
// TryParseCellReference
// ---------------------------------------------------------------------------

bool XlsxWorkbookSerializerCommon::TryParseCellReference(
    std::string_view cellReference,
    CellAddress& address)
{
    try {
        address = CellAddress::Parse(cellReference);
        return true;
    } catch (...) {
        address = CellAddress();
        return false;
    }
}

}}  // namespace Aspose::Cells_FOSS
