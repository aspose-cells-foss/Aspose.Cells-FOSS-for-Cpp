#include "aspose/cells_foss/XlsxWorkbookWorksheetWriter.h"
#include "XlsxSavePlan.h"
#include "XlsxWorkbookTables.h"

#include "aspose/cells_foss/SaveOptions.h"
#include "aspose/cells_foss/StylesheetSaveContext.h"
#include "aspose/cells_foss/XlsxWorkbookAutoFilter.h"
#include "aspose/cells_foss/XlsxWorkbookConditionalFormatting.h"
#include "aspose/cells_foss/XlsxWorkbookHyperlinks.h"
#include "aspose/cells_foss/XlsxWorkbookPageSetup.h"
#include "aspose/cells_foss/XlsxWorkbookSerializerCommon.h"
#include "aspose/cells_foss/XlsxWorkbookStyles.h"
#include "aspose/cells_foss/XlsxWorkbookValidations.h"
#include "aspose/cells_foss/XlsxWorkbookWorksheetProtection.h"
#include "aspose/cells_foss/XlsxWorkbookWorksheetViews.h"
#include "aspose/cells_foss/core/DateSerialConverter.h"
#include "aspose/cells_foss/core/InvariantNumber.h"
#include "aspose/cells_foss/core/SharedStringRepository.h"
#include "aspose/cells_foss/core/StyleValue.h"
#include "aspose/cells_foss/core/WorksheetModel.h"

#include <algorithm>
#include <limits>
#include <memory>
#include <set>
#include <string>
#include <utility>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

using Attrs = std::vector<std::pair<std::string, std::string>>;
using Children = std::vector<XmlElement>;

using Core::CellAddress;
using Core::CellRecord;
using Core::ColumnRangeModel;
using Core::DateSystem;
using Core::MergeRegion;
using Core::RowModel;
using Core::SharedStringRepository;
using Core::StyleValue;
using Core::WorksheetModel;

namespace {

const XNamespace& MainNs = XlsxWorkbookSerializerCommon::MainNs;
const XNamespace& RelationshipNs = XlsxWorkbookSerializerCommon::RelationshipNs;

/// Creates a text node (not a named element, just raw text content).
XmlElement MakeTextNode(std::string text)
{
    auto node = std::make_shared<XmlNodeData>();
    node->isTextNode = true;
    node->text = std::move(text);
    return XmlElement::MakeElement(std::move(node));
}

/// Formats a double using round-trip precision (equivalent to C# "R" format).
std::string DoubleToRoundTrip(double value)
{
    return Core::InvariantNumber::FormatDoubleRoundTrip(value);
}

/// Creates an element with a single text child.
XmlElement ElemText(const std::string& qualifiedName, std::string text)
{
    auto elem = XmlElement::MakeElement(std::string(qualifiedName));
    elem.AddChild(MakeTextNode(std::move(text)));
    return elem;
}

int CompareMergeRegions(const MergeRegion& left, const MergeRegion& right)
{
    int cmp = left.GetFirstRow() - right.GetFirstRow();
    if (cmp != 0) return cmp;
    cmp = left.GetFirstColumn() - right.GetFirstColumn();
    if (cmp != 0) return cmp;
    cmp = left.GetTotalRows() - right.GetTotalRows();
    if (cmp != 0) return cmp;
    return left.GetTotalColumns() - right.GetTotalColumns();
}

int CompareColumnRangesByBounds(const ColumnRangeModel& left,
                                const ColumnRangeModel& right)
{
    const int minCmp = left.GetMinColumnIndex() - right.GetMinColumnIndex();
    if (minCmp != 0) {
        return minCmp;
    }
    return left.GetMaxColumnIndex() - right.GetMaxColumnIndex();
}

std::vector<std::pair<CellAddress, CellRecord>>
CollectPersistedCells(const WorksheetModel& worksheet,
                      const StyleValue& workbookDefaultStyle)
{
    return XlsxWorkbookTables::CollectEffectiveCells(worksheet, workbookDefaultStyle);
}

std::vector<XmlElement> BuildColumnElements(
    const std::vector<ColumnRangeModel>& columns,
    const StylesheetSaveContext& stylesheet)
{
    std::vector<XmlElement> columnElements;
    columnElements.reserve(columns.size());
    for (const auto& column : columns) {
        columnElements.push_back(
            XlsxWorkbookWorksheetWriter::BuildColumnElement(column, stylesheet));
    }
    return columnElements;
}

std::vector<std::pair<CellAddress, CellRecord>> GetRowCells(
    const std::vector<std::pair<CellAddress, CellRecord>>& persistedCells,
    int rowIndex,
    std::size_t& startIndex)
{
    std::vector<std::pair<CellAddress, CellRecord>> rowCells;
    while (startIndex < persistedCells.size() &&
           persistedCells[startIndex].first.GetRowIndex() < rowIndex) {
        ++startIndex;
    }
    while (startIndex < persistedCells.size()) {
        const auto& pair = persistedCells[startIndex];
        if (pair.first.GetRowIndex() != rowIndex) {
            break;
        }
        rowCells.push_back(pair);
        ++startIndex;
    }
    return rowCells;
}

XmlElement BuildSheetFormatPrElement(const WorksheetModel& worksheet)
{
    if (!worksheet.GetBaseColumnWidth().has_value() &&
        !worksheet.GetDefaultColumnWidth().has_value() &&
        !worksheet.GetDefaultRowHeight().has_value() &&
        !worksheet.GetCustomHeight().has_value()) {
        return XmlElement();
    }

    auto element = XmlElement::MakeElement(MainNs + "sheetFormatPr");
    if (worksheet.GetBaseColumnWidth().has_value()) {
        element.SetAttribute("baseColWidth",
                             std::to_string(*worksheet.GetBaseColumnWidth()));
    }
    if (worksheet.GetDefaultColumnWidth().has_value()) {
        element.SetAttribute(
            "defaultColWidth",
            Core::InvariantNumber::FormatDoubleFixedTrimmed(
                *worksheet.GetDefaultColumnWidth(), 4));
    }

    // defaultRowHeight is required by the OOXML schema whenever sheetFormatPr is present.
    const double defaultRowHeight = worksheet.GetDefaultRowHeight().value_or(15.0);
    element.SetAttribute(
        "defaultRowHeight",
        Core::InvariantNumber::FormatDoubleFixedTrimmed(defaultRowHeight, 4));

    if (worksheet.GetCustomHeight().has_value() && *worksheet.GetCustomHeight()) {
        element.SetAttribute("customHeight", "1");
    }

    return element;
}

std::vector<MergeRegion> SortMergeRegions(
    const std::vector<MergeRegion>& mergeRegions)
{
    std::vector<MergeRegion> sortedRegions(mergeRegions.begin(), mergeRegions.end());
    std::sort(sortedRegions.begin(), sortedRegions.end(),
              [](const MergeRegion& l, const MergeRegion& r) {
                  return CompareMergeRegions(l, r) < 0;
              });
    return sortedRegions;
}

std::vector<XmlElement> BuildMergeCellElements(
    const std::vector<MergeRegion>& mergeRegions)
{
    std::vector<XmlElement> mergeCellElements;
    mergeCellElements.reserve(mergeRegions.size());
    for (const auto& region : mergeRegions) {
        mergeCellElements.push_back(XmlElement::MakeElement(
            MainNs + "mergeCell",
            Attrs{{"ref", XlsxWorkbookSerializerCommon::ToRangeReference(region)}},
            Children{}));
    }
    return mergeCellElements;
}

}  // anonymous namespace

// ---------------------------------------------------------------------------
// BuildWorksheet
// ---------------------------------------------------------------------------

XmlDocument XlsxWorkbookWorksheetWriter::BuildWorksheet(
    WorksheetModel& worksheet,
    const StyleValue& workbookDefaultStyle,
    DateSystem dateSystem,
    SharedStringRepository& sharedStrings,
    const SaveOptions& options,
    StylesheetSaveContext& stylesheet,
    const WorksheetSavePlan* worksheetPlan)
{
    auto persistedCells = CollectPersistedCells(worksheet, workbookDefaultStyle);
    auto worksheetElement = XmlElement::MakeElement(
        MainNs + "worksheet",
        Attrs{{"xmlns:r", RelationshipNs.GetUri()}},
        Children{});

    auto sheetProperties = XlsxWorkbookWorksheetViews::BuildWorksheetSheetProperties(worksheet);
    if (!sheetProperties.IsNull()) {
        worksheetElement.AddChild(std::move(sheetProperties));
    }

    std::vector<MergeRegion> dimensionRegions = worksheet.GetMergeRegions();
    for (const auto& tablePtr : worksheet.GetListObjects()) {
        if (tablePtr) {
            const int rows = (std::max)(1, tablePtr->GetEndRow() - tablePtr->GetStartRow() + 1);
            const int cols = (std::max)(1, tablePtr->GetEndColumn() - tablePtr->GetStartColumn() + 1);
            dimensionRegions.emplace_back(
                tablePtr->GetStartRow(), tablePtr->GetStartColumn(), rows, cols);
        }
    }

    auto dimensionReference = CalculateDimensionReference(
        persistedCells, dimensionRegions);
    if (!dimensionReference.empty()) {
        worksheetElement.AddChild(XmlElement::MakeElement(
            MainNs + "dimension",
            Attrs{{"ref", dimensionReference}},
            Children{}));
    }

    auto sheetViews = XlsxWorkbookWorksheetViews::BuildWorksheetViewsElement(worksheet);
    if (!sheetViews.IsNull()) {
        worksheetElement.AddChild(std::move(sheetViews));
    }

    auto sheetFormatPr = BuildSheetFormatPrElement(worksheet);
    if (!sheetFormatPr.IsNull()) {
        worksheetElement.AddChild(std::move(sheetFormatPr));
    }

    auto normalizedColumns = NormalizeColumnRanges(worksheet.GetColumns());
    if (!normalizedColumns.empty()) {
        worksheetElement.AddChild(XmlElement::MakeElement(
            MainNs + "cols", Attrs{}, BuildColumnElements(normalizedColumns, stylesheet)));
    }

    auto sheetData = XmlElement::MakeElement(MainNs + "sheetData", Attrs{}, Children{});
    const RowModel defaultRowModel;
    const auto rowIndexes = GetWorksheetRowIndexes(persistedCells, worksheet.GetRows());
    std::size_t persistedCellIndex = 0;
    for (const int rowIndex : rowIndexes) {
        auto rowCells = GetRowCells(persistedCells, rowIndex, persistedCellIndex);
        auto rowIt = worksheet.GetRows().find(rowIndex);
        const RowModel& rowModel =
            (rowIt != worksheet.GetRows().end()) ? rowIt->second : defaultRowModel;
        if (rowCells.empty() && !HasRowMetadata(rowModel)) {
            continue;
        }
        sheetData.AddChild(BuildRowElement(rowIndex, rowModel, rowCells,
                                           dateSystem, sharedStrings, options, stylesheet));
    }

    worksheetElement.AddChild(std::move(sheetData));

    auto sheetProtection = XlsxWorkbookWorksheetProtection::BuildSheetProtectionElement(worksheet);
    if (!sheetProtection.IsNull()) {
        worksheetElement.AddChild(std::move(sheetProtection));
    }

    auto autoFilter = XlsxWorkbookAutoFilter::BuildAutoFilterElement(
        worksheet, stylesheet);
    if (!autoFilter.IsNull()) {
        worksheetElement.AddChild(std::move(autoFilter));
    }

    auto mergeRegions = SortMergeRegions(worksheet.GetMergeRegions());
    if (!mergeRegions.empty()) {
        auto mergeCells = XmlElement::MakeElement(
            MainNs + "mergeCells",
            Attrs{{"count", std::to_string(mergeRegions.size())}},
            BuildMergeCellElements(mergeRegions));
        worksheetElement.AddChild(std::move(mergeCells));
    }

    auto condFormattingElements =
        XlsxWorkbookConditionalFormatting::BuildConditionalFormattingElements(
            worksheet, stylesheet);
    for (auto& elem : condFormattingElements) {
        worksheetElement.AddChild(std::move(elem));
    }

    auto dataValidations = XlsxWorkbookValidations::BuildDataValidationsElement(worksheet);
    if (!dataValidations.IsNull()) {
        worksheetElement.AddChild(std::move(dataValidations));
    }

    auto hyperlinks = XlsxWorkbookHyperlinks::BuildHyperlinksElement(worksheet);
    if (!hyperlinks.IsNull()) {
        worksheetElement.AddChild(std::move(hyperlinks));
    }

    auto printOptions = XlsxWorkbookPageSetup::BuildPrintOptionsElement(worksheet.GetPageSetup());
    if (!printOptions.IsNull()) {
        worksheetElement.AddChild(std::move(printOptions));
    }

    auto pageMargins = XlsxWorkbookPageSetup::BuildPageMarginsElement(worksheet.GetPageSetup());
    if (!pageMargins.IsNull()) {
        worksheetElement.AddChild(std::move(pageMargins));
    }

    auto pageSetup = XlsxWorkbookPageSetup::BuildPageSetupElement(worksheet.GetPageSetup());
    if (!pageSetup.IsNull()) {
        worksheetElement.AddChild(std::move(pageSetup));
    }

    auto headerFooter = XlsxWorkbookPageSetup::BuildHeaderFooterElement(worksheet.GetPageSetup());
    if (!headerFooter.IsNull()) {
        worksheetElement.AddChild(std::move(headerFooter));
    }

    auto rowBreaks = XlsxWorkbookPageSetup::BuildRowBreaksElement(worksheet.GetPageSetup());
    if (!rowBreaks.IsNull()) {
        worksheetElement.AddChild(std::move(rowBreaks));
    }

    auto columnBreaks = XlsxWorkbookPageSetup::BuildColumnBreaksElement(worksheet.GetPageSetup());
    if (!columnBreaks.IsNull()) {
        worksheetElement.AddChild(std::move(columnBreaks));
    }

    // Strict CT_Worksheet tail order: drawing? -> legacyDrawing? -> tableParts?
    if (worksheetPlan != nullptr) {
        if (!worksheetPlan->drawingRelId.empty()) {
            auto drawing = XmlElement::MakeElement(MainNs + "drawing");
            drawing.SetAttribute(RelationshipNs + "id", worksheetPlan->drawingRelId);
            worksheetElement.AddChild(std::move(drawing));
        }

        if (!worksheetPlan->vmlDrawingRelId.empty()) {
            auto legacyDrawing = XmlElement::MakeElement(MainNs + "legacyDrawing");
            legacyDrawing.SetAttribute(RelationshipNs + "id", worksheetPlan->vmlDrawingRelId);
            worksheetElement.AddChild(std::move(legacyDrawing));
        }

        auto tableParts = XlsxWorkbookTables::BuildTablePartsElement(worksheetPlan->tableRelIds);
        if (!tableParts.IsNull()) {
            worksheetElement.AddChild(std::move(tableParts));
        }
    }

    return XmlDocument::Build(worksheetElement);
}

// ---------------------------------------------------------------------------
// BuildRowElement
// ---------------------------------------------------------------------------

XmlElement XlsxWorkbookWorksheetWriter::BuildRowElement(
    int rowIndex,
    const RowModel& rowModel,
    const std::vector<std::pair<CellAddress, CellRecord>>& rowCells,
    DateSystem dateSystem,
    SharedStringRepository& sharedStrings,
    const SaveOptions& options,
    StylesheetSaveContext& stylesheet)
{
    auto row = XmlElement::MakeElement(
        MainNs + "row",
        Attrs{{"r", std::to_string(rowIndex + 1)}},
        Children{});

    if (rowModel.GetHeight().has_value()) {
        row.SetAttribute("ht", DoubleToRoundTrip(*rowModel.GetHeight()));
        row.SetAttribute("customHeight", "1");
    }

    if (rowModel.GetHidden()) {
        row.SetAttribute("hidden", "1");
    }

    if (rowModel.GetStyle().has_value()) {
        row.SetAttribute("s", std::to_string(stylesheet.GetStyleIndex(*rowModel.GetStyle())));
        row.SetAttribute("customFormat", "1");
    } else if (rowModel.GetStyleIndex().has_value() && *rowModel.GetStyleIndex() >= 0) {
        row.SetAttribute("s", std::to_string(*rowModel.GetStyleIndex()));
        row.SetAttribute("customFormat", "1");
    }

    for (const auto& pair : rowCells) {
        row.AddChild(BuildCell(pair.first, pair.second, dateSystem,
                               sharedStrings, options, stylesheet));
    }

    return row;
}

// ---------------------------------------------------------------------------
// BuildColumnElement
// ---------------------------------------------------------------------------

XmlElement XlsxWorkbookWorksheetWriter::BuildColumnElement(
    const ColumnRangeModel& column,
    const StylesheetSaveContext& stylesheet)
{
    auto element = XmlElement::MakeElement(
        MainNs + "col",
        Attrs{{"min", std::to_string(column.GetMinColumnIndex() + 1)},
              {"max", std::to_string(column.GetMaxColumnIndex() + 1)}},
        Children{});

    if (column.GetWidth().has_value()) {
        element.SetAttribute("width", DoubleToRoundTrip(*column.GetWidth()));
        element.SetAttribute("customWidth", "1");
    }

    if (column.GetHidden()) {
        element.SetAttribute("hidden", "1");
    }

    if (column.GetStyle().has_value()) {
        element.SetAttribute("style", std::to_string(stylesheet.GetStyleIndex(*column.GetStyle())));
    } else if (column.GetStyleIndex().has_value() && *column.GetStyleIndex() >= 0) {
        element.SetAttribute("style", std::to_string(*column.GetStyleIndex()));
    }

    return element;
}

XmlElement XlsxWorkbookWorksheetWriter::BuildColumnElement(
    const ColumnRangeModel& column)
{
    auto element = XmlElement::MakeElement(
        MainNs + "col",
        Attrs{{"min", std::to_string(column.GetMinColumnIndex() + 1)},
              {"max", std::to_string(column.GetMaxColumnIndex() + 1)}},
        Children{});

    if (column.GetWidth().has_value()) {
        element.SetAttribute("width", DoubleToRoundTrip(*column.GetWidth()));
        element.SetAttribute("customWidth", "1");
    }

    if (column.GetHidden()) {
        element.SetAttribute("hidden", "1");
    }

    if (column.GetStyleIndex().has_value() && *column.GetStyleIndex() >= 0) {
        element.SetAttribute("style", std::to_string(*column.GetStyleIndex()));
    }

    return element;
}

// ---------------------------------------------------------------------------
// BuildCell
// ---------------------------------------------------------------------------

XmlElement XlsxWorkbookWorksheetWriter::BuildCell(
    const CellAddress& address,
    const CellRecord& record,
    DateSystem dateSystem,
    SharedStringRepository& sharedStrings,
    const SaveOptions& options,
    StylesheetSaveContext& stylesheet)
{
    auto cell = XmlElement::MakeElement(
        MainNs + "c",
        Attrs{{"r", address.ToString()}},
        Children{});

    const int styleIndex = stylesheet.GetStyleIndex(record);
    if (styleIndex > 0) {
        cell.SetAttribute("s", std::to_string(styleIndex));
    }

    const bool hasFormula = !record.GetFormula().empty();
    if (hasFormula) {
        cell.AddChild(ElemText(MainNs + "f", record.GetFormula()));
    }

    const auto& value = record.GetValue();
    if (value.IsEmpty()) {
        return cell;
    }

    if (record.GetKind() == Core::CellValueKind::Error) {
        cell.SetAttribute("t", "e");
        cell.AddChild(ElemText(MainNs + "v",
                               value.IsString() ? value.AsString() : std::string()));
        return cell;
    }

    if (value.IsString()) {
        const auto text = value.AsString();
        if (hasFormula) {
            cell.SetAttribute("t", "str");
            cell.AddChild(ElemText(MainNs + "v", text));
        } else if (options.GetUseSharedStrings()) {
            int sharedIndex = 0;
            if (!sharedStrings.TryGetIndex(text, sharedIndex)) {
                sharedIndex = sharedStrings.Intern(text);
            }
            cell.SetAttribute("t", "s");
            cell.AddChild(ElemText(MainNs + "v", std::to_string(sharedIndex)));
        } else {
            cell.SetAttribute("t", "inlineStr");
            cell.AddChild(XmlElement::MakeElement(MainNs + "is", Attrs{},
                Children{XlsxWorkbookSerializerCommon::CreateTextElement(text)}));
        }
    } else if (value.IsBool()) {
        cell.SetAttribute("t", "b");
        cell.AddChild(ElemText(MainNs + "v", value.AsBool() ? "1" : "0"));
    } else if (value.IsDateTime()) {
        const auto dateTime = value.AsDateTime();
        cell.AddChild(ElemText(MainNs + "v",
            DoubleToRoundTrip(Core::DateSerialConverter::ToSerial(dateTime, dateSystem))));
    } else if (value.IsInteger()) {
        cell.AddChild(ElemText(MainNs + "v", std::to_string(value.AsInteger())));
    } else if (value.IsDouble()) {
        cell.AddChild(ElemText(MainNs + "v", DoubleToRoundTrip(value.AsDouble())));
    }

    return cell;
}

// ---------------------------------------------------------------------------
// HasRowMetadata
// ---------------------------------------------------------------------------

bool XlsxWorkbookWorksheetWriter::HasRowMetadata(const RowModel& rowModel)
{
    return rowModel.GetHeight().has_value()
        || rowModel.GetHidden()
        || rowModel.GetStyleIndex().has_value()
        || rowModel.GetStyle().has_value();
}

// ---------------------------------------------------------------------------
// HasColumnMetadata
// ---------------------------------------------------------------------------

bool XlsxWorkbookWorksheetWriter::HasColumnMetadata(
    const ColumnRangeModel& column)
{
    return column.GetWidth().has_value()
        || column.GetHidden()
        || column.GetStyleIndex().has_value()
        || column.GetStyle().has_value();
}

// ---------------------------------------------------------------------------
// GetWorksheetRowIndexes
// ---------------------------------------------------------------------------

std::vector<int> XlsxWorkbookWorksheetWriter::GetWorksheetRowIndexes(
    const std::vector<std::pair<CellAddress, CellRecord>>& persistedCells,
    const std::unordered_map<int, RowModel>& rows)
{
    std::set<int> indexSet;
    for (const auto& pair : persistedCells) {
        indexSet.insert(pair.first.GetRowIndex());
    }
    for (const auto& [rowIndex, _] : rows) {
        (void)_;
        indexSet.insert(rowIndex);
    }
    return std::vector<int>(indexSet.begin(), indexSet.end());
}

// ---------------------------------------------------------------------------
// NormalizeColumnRanges
// ---------------------------------------------------------------------------

std::vector<ColumnRangeModel> XlsxWorkbookWorksheetWriter::NormalizeColumnRanges(
    const std::vector<ColumnRangeModel>& columns)
{
    std::vector<ColumnRangeModel> ordered;
    for (const auto& column : columns) {
        if (!HasColumnMetadata(column)) {
            continue;
        }
        ColumnRangeModel copy;
        copy.SetMinColumnIndex(column.GetMinColumnIndex());
        copy.SetMaxColumnIndex(column.GetMaxColumnIndex());
        copy.SetWidth(column.GetWidth());
        copy.SetHidden(column.GetHidden());
        copy.SetStyleIndex(column.GetStyleIndex());
        if (column.GetStyle().has_value()) {
            copy.SetStyle(column.GetStyle()->Clone());
        }
        ordered.push_back(std::move(copy));
    }

    std::sort(ordered.begin(), ordered.end(),
              [](const ColumnRangeModel& l, const ColumnRangeModel& r) {
                  return CompareColumnRangesByBounds(l, r) < 0;
              });

    if (ordered.empty()) {
        return ordered;
    }

    std::vector<ColumnRangeModel> normalized;
    normalized.push_back(ordered[0]);
    for (std::size_t index = 1; index < ordered.size(); ++index) {
        auto& current = ordered[index];
        auto& previous = normalized.back();
        if (previous.GetMaxColumnIndex() + 1 >= current.GetMinColumnIndex()
            && ColumnMetadataEqual(previous, current)) {
            previous.SetMaxColumnIndex(
                std::max(previous.GetMaxColumnIndex(), current.GetMaxColumnIndex()));
            continue;
        }
        normalized.push_back(current);
    }

    return normalized;
}

// ---------------------------------------------------------------------------
// ColumnMetadataEqual
// ---------------------------------------------------------------------------

bool XlsxWorkbookWorksheetWriter::ColumnMetadataEqual(
    const ColumnRangeModel& left,
    const ColumnRangeModel& right)
{
    if (left.GetWidth() != right.GetWidth() ||
        left.GetHidden() != right.GetHidden()) {
        return false;
    }

    if (left.GetStyle().has_value() || right.GetStyle().has_value()) {
        if (!left.GetStyle().has_value() || !right.GetStyle().has_value()) {
            return false;
        }
        return XlsxWorkbookStyles::StylesEqual(*left.GetStyle(), *right.GetStyle());
    }

    return left.GetStyleIndex() == right.GetStyleIndex();
}

// ---------------------------------------------------------------------------
// CalculateDimensionReference
// ---------------------------------------------------------------------------

std::string XlsxWorkbookWorksheetWriter::CalculateDimensionReference(
    const std::vector<std::pair<CellAddress, CellRecord>>& persistedCells,
    const std::vector<MergeRegion>& mergeRegions)
{
    const bool hasCells = !persistedCells.empty();
    const bool hasMerges = !mergeRegions.empty();
    if (!hasCells && !hasMerges) {
        return std::string();
    }

    int minRow = (std::numeric_limits<int>::max)();
    int minColumn = (std::numeric_limits<int>::max)();
    int maxRow = (std::numeric_limits<int>::min)();
    int maxColumn = (std::numeric_limits<int>::min)();

    for (const auto& pair : persistedCells) {
        minRow = (std::min)(minRow, pair.first.GetRowIndex());
        minColumn = (std::min)(minColumn, pair.first.GetColumnIndex());
        maxRow = (std::max)(maxRow, pair.first.GetRowIndex());
        maxColumn = (std::max)(maxColumn, pair.first.GetColumnIndex());
    }

    for (const auto& region : mergeRegions) {
        minRow = (std::min)(minRow, region.GetFirstRow());
        minColumn = (std::min)(minColumn, region.GetFirstColumn());
        maxRow = (std::max)(maxRow, region.GetFirstRow() + region.GetTotalRows() - 1);
        maxColumn = (std::max)(maxColumn, region.GetFirstColumn() + region.GetTotalColumns() - 1);
    }

    const auto firstAddress = CellAddress(minRow, minColumn).ToString();
    const auto lastAddress = CellAddress(maxRow, maxColumn).ToString();
    return firstAddress == lastAddress
        ? firstAddress
        : firstAddress + ":" + lastAddress;
}

}}  // namespace Aspose::Cells_FOSS
