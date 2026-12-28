#include "XlsxWorkbookTables.h"

#include "aspose/cells_foss/InvalidFileFormatException.h"
#include "aspose/cells_foss/LoadIssue.h"
#include "aspose/cells_foss/XlsxWorkbookArchiveHelpers.h"
#include "aspose/cells_foss/XlsxWorkbookSerializerCommon.h"
#include "aspose/cells_foss/core/CellAddress.h"
#include "aspose/cells_foss/core/ListColumnModel.h"

#include <algorithm>
#include <cctype>
#include <memory>
#include <string>
#include <unordered_map>
#include <utility>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

namespace {

using Attrs = std::vector<std::pair<std::string, std::string>>;
using Children = std::vector<XmlElement>;

const XNamespace& MainNs = XlsxWorkbookSerializerCommon::MainNs;
const XNamespace& RelationshipNs = XlsxWorkbookSerializerCommon::RelationshipNs;

XmlElement MakeTextNode(std::string text)
{
    auto node = std::make_shared<XmlNodeData>();
    node->isTextNode = true;
    node->text = std::move(text);
    return XmlElement::MakeElement(std::move(node));
}

XmlElement MakeElementWithText(const std::string& qualifiedName, std::string text)
{
    auto elem = XmlElement::MakeElement(qualifiedName);
    elem.AddChild(MakeTextNode(std::move(text)));
    return elem;
}

std::string ToLowerAscii(std::string_view value)
{
    std::string out;
    out.reserve(value.size());
    for (char ch : value) {
        out.push_back(static_cast<char>(std::tolower(static_cast<unsigned char>(ch))));
    }
    return out;
}

bool IsNullOrWhiteSpace(std::string_view value)
{
    return value.find_first_not_of(" \t\n\r\f\v") == std::string_view::npos;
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

std::string BuildAutoFilterRef(const Core::ListObjectModel& model)
{
    const int dataEndRow = model.GetShowTotals()
        ? (std::max)(model.GetStartRow(), model.GetEndRow() - 1)
        : model.GetEndRow();
    const std::string startAddress =
        Core::CellAddress(model.GetStartRow(), model.GetStartColumn()).ToString();
    const std::string endAddress =
        Core::CellAddress(dataEndRow, model.GetEndColumn()).ToString();
    return startAddress + ":" + endAddress;
}

XmlElement BuildTableColumnElement(const Core::ListColumnModel& column)
{
    auto element = XmlElement::MakeElement(
        MainNs + "tableColumn",
        Attrs{
            {"id", std::to_string(column.GetId())},
            {"name", column.GetName()},
        },
        Children{});

    const std::string& function = column.GetTotalsRowFunction();
    if (!function.empty() && function != "none") {
        element.SetAttribute("totalsRowFunction", function);
    }

    if (function.empty() || function == "none") {
        if (!column.GetTotalsRowLabel().empty()) {
            element.SetAttribute("totalsRowLabel", column.GetTotalsRowLabel());
        }
    }

    // Strict CT_TableColumn child element order: calculatedColumnFormula -> totalsRowFormula.
    if (!column.GetCalculatedColumnFormula().empty()) {
        element.AddChild(MakeElementWithText(
            MainNs + "calculatedColumnFormula", column.GetCalculatedColumnFormula()));
    }

    if (function == "custom" && !column.GetTotalsRowFormula().empty()) {
        // OOXML CT_TableColumn requires <totalsRowFormula> as a child element without leading '='.
        const std::string normalizedFormula =
            XlsxWorkbookArchiveHelpers::NormalizeFormula(column.GetTotalsRowFormula());
        if (!normalizedFormula.empty()) {
            element.AddChild(MakeElementWithText(
                MainNs + "totalsRowFormula", normalizedFormula));
        }
    }

    return element;
}

XmlElement BuildTableStyleInfoElement(const Core::ListObjectModel& model)
{
    if (model.GetTableStyleName().empty()) {
        return XmlElement();
    }

    return XmlElement::MakeElement(
        MainNs + "tableStyleInfo",
        Attrs{
            {"name", model.GetTableStyleName()},
            {"showFirstColumn", model.GetShowFirstColumn() ? "1" : "0"},
            {"showLastColumn", model.GetShowLastColumn() ? "1" : "0"},
            {"showRowStripes", model.GetShowRowStripes() ? "1" : "0"},
            {"showColumnStripes", model.GetShowColumnStripes() ? "1" : "0"},
        },
        Children{});
}

bool TryParseTableRef(
    std::string_view tableRef,
    int& startRow,
    int& startColumn,
    int& endRow,
    int& endColumn)
{
    startRow = 0;
    startColumn = 0;
    endRow = 0;
    endColumn = 0;

    if (IsNullOrWhiteSpace(tableRef)) {
        return false;
    }

    const auto colonPos = tableRef.find(':');
    if (colonPos == std::string_view::npos ||
        tableRef.find(':', colonPos + 1) != std::string_view::npos) {
        return false;
    }

    Core::CellAddress first;
    Core::CellAddress last;
    if (!XlsxWorkbookSerializerCommon::TryParseCellReference(tableRef.substr(0, colonPos), first) ||
        !XlsxWorkbookSerializerCommon::TryParseCellReference(tableRef.substr(colonPos + 1), last)) {
        return false;
    }

    if (last.GetRowIndex() < first.GetRowIndex() ||
        last.GetColumnIndex() < first.GetColumnIndex()) {
        return false;
    }

    startRow = first.GetRowIndex();
    startColumn = first.GetColumnIndex();
    endRow = last.GetRowIndex();
    endColumn = last.GetColumnIndex();
    return true;
}

std::unordered_map<std::string, std::string> LoadWorksheetTableTargets(
    const ZipArchive& archive,
    std::string_view worksheetUri)
{
    const std::string relsUri = GetWorksheetRelsUri(worksheetUri);
    const auto rels = XlsxWorkbookArchiveHelpers::LoadPackageRelationships(
        archive, relsUri, worksheetUri);

    std::unordered_map<std::string, std::string> targets;
    for (const auto& rel : rels) {
        if (rel.id.empty() || rel.resolvedPartUri.empty()) {
            continue;
        }
        if (!XlsxWorkbookArchiveHelpers::RelationshipPointsTo(
                rel.type, XlsxWorkbookTables::TableRelationshipType)) {
            continue;
        }
        targets[ToLowerAscii(rel.id)] = rel.resolvedPartUri;
    }

    return targets;
}

void LoadTableColumns(
    Core::ListObjectModel& model,
    const XmlElement& root,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName)
{
    const auto tableColumnsElement = root.GetElement(MainNs + "tableColumns");
    if (tableColumnsElement.IsNull()) {
        const int expectedCount = model.GetEndColumn() - model.GetStartColumn() + 1;
        for (int c = 0; c < expectedCount; ++c) {
            model.GetColumns().push_back(std::make_shared<Core::ListColumnModel>(
                c + 1, "Column" + std::to_string(c + 1)));
        }

        LoadIssue issue(
            "TBL-R004",
            DiagnosticSeverity::Recoverable,
            "Table columns element was missing; default column names were synthesized.",
            true);
        issue.SetSheetName(sheetName);
        XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
        return;
    }

    const auto columnElements = tableColumnsElement.GetElements(MainNs + "tableColumn");
    for (const auto& columnElement : columnElements) {
        const auto idAttr = XlsxWorkbookArchiveHelpers::ParseIntAttribute(
            columnElement.GetAttribute("id"));
        const auto nameAttr = columnElement.GetAttribute("name");
        const std::string name = nameAttr.IsNull() ? std::string() : nameAttr.GetValue();
        const int columnId = (idAttr.has_value() && *idAttr > 0)
            ? *idAttr
            : static_cast<int>(model.GetColumns().size()) + 1;

        auto columnModel = std::make_shared<Core::ListColumnModel>(columnId, name);

        const auto funcAttr = columnElement.GetAttribute("totalsRowFunction");
        columnModel->SetTotalsRowFunction(
            funcAttr.IsNull() ? std::string("none") : funcAttr.GetValue());

        const auto labelAttr = columnElement.GetAttribute("totalsRowLabel");
        if (!labelAttr.IsNull()) {
            columnModel->SetTotalsRowLabel(labelAttr.GetValue());
        }

        // Preserve <calculatedColumnFormula> child element on round-trip.
        const auto calcFormulaElem = columnElement.GetElement(MainNs + "calculatedColumnFormula");
        if (!calcFormulaElem.IsNull()) {
            columnModel->SetCalculatedColumnFormula(calcFormulaElem.GetValue());
        }

        // Standard OOXML stores <totalsRowFormula> as a child element; fall back to
        // legacy totalsRowFormula attribute for compatibility with .NET 26.7.0 outputs.
        const auto totalsFormulaElem = columnElement.GetElement(MainNs + "totalsRowFormula");
        if (!totalsFormulaElem.IsNull()) {
            columnModel->SetTotalsRowFormula(totalsFormulaElem.GetValue());
        } else {
            const auto totalsFormulaAttr = columnElement.GetAttribute("totalsRowFormula");
            if (!totalsFormulaAttr.IsNull()) {
                columnModel->SetTotalsRowFormula(totalsFormulaAttr.GetValue());
            }
        }

        model.GetColumns().push_back(std::move(columnModel));
    }
}

void LoadTableStyleInfo(Core::ListObjectModel& model, const XmlElement& root)
{
    const auto styleInfoElement = root.GetElement(MainNs + "tableStyleInfo");
    if (styleInfoElement.IsNull()) {
        return;
    }

    const auto nameAttr = styleInfoElement.GetAttribute("name");
    model.SetTableStyleName(nameAttr.IsNull() ? std::string() : nameAttr.GetValue());
    model.SetShowFirstColumn(
        XlsxWorkbookArchiveHelpers::ParseBoolAttribute(
            styleInfoElement.GetAttribute("showFirstColumn")));
    model.SetShowLastColumn(
        XlsxWorkbookArchiveHelpers::ParseBoolAttribute(
            styleInfoElement.GetAttribute("showLastColumn")));
    model.SetShowRowStripes(
        XlsxWorkbookArchiveHelpers::ParseBoolAttribute(
            styleInfoElement.GetAttribute("showRowStripes")));
    model.SetShowColumnStripes(
        XlsxWorkbookArchiveHelpers::ParseBoolAttribute(
            styleInfoElement.GetAttribute("showColumnStripes")));
}

std::shared_ptr<Core::ListObjectModel> LoadTableModel(
    const XmlDocument& tableDocument,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName)
{
    const auto& root = tableDocument.GetRoot();
    if (root.IsNull()) {
        return nullptr;
    }

    const auto refAttr = root.GetAttribute("ref");
    if (refAttr.IsNull() || refAttr.GetValue().empty()) {
        LoadIssue issue(
            "TBL-L001",
            DiagnosticSeverity::LossyRecoverable,
            "Table ref attribute is missing and the table was dropped.",
            true,
            true);
        issue.SetSheetName(sheetName);
        XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
        return nullptr;
    }

    const std::string& tableRef = refAttr.GetValue();
    int startRow = 0;
    int startColumn = 0;
    int endRow = 0;
    int endColumn = 0;
    if (!TryParseTableRef(tableRef, startRow, startColumn, endRow, endColumn)) {
        if (options.GetStrictMode()) {
            throw InvalidFileFormatException("Table ref '" + tableRef + "' is invalid.");
        }

        LoadIssue issue(
            "TBL-L001",
            DiagnosticSeverity::LossyRecoverable,
            "Table ref '" + tableRef + "' is invalid and the table was dropped.",
            true,
            true);
        issue.SetSheetName(sheetName);
        XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
        return nullptr;
    }

    auto model = std::make_shared<Core::ListObjectModel>();
    model->SetStartRow(startRow);
    model->SetStartColumn(startColumn);
    model->SetEndRow(endRow);
    model->SetEndColumn(endColumn);

    const auto displayNameAttr = root.GetAttribute("displayName");
    const auto nameAttr = root.GetAttribute("name");
    const auto commentAttr = root.GetAttribute("comment");

    std::string displayName = displayNameAttr.IsNull() ? std::string() : displayNameAttr.GetValue();
    std::string name = nameAttr.IsNull() ? displayName : nameAttr.GetValue();
    if (displayName.empty()) {
        displayName = name;
    }
    if (name.empty()) {
        name = displayName;
    }

    model->SetDisplayName(std::move(displayName));
    model->SetName(std::move(name));
    model->SetComment(commentAttr.IsNull() ? std::string() : commentAttr.GetValue());

    const auto headerRowCount = XlsxWorkbookArchiveHelpers::ParseIntAttribute(
        root.GetAttribute("headerRowCount"));
    model->SetShowHeaderRow(!headerRowCount.has_value() || *headerRowCount != 0);

    const auto totalsRowCount = XlsxWorkbookArchiveHelpers::ParseIntAttribute(
        root.GetAttribute("totalsRowCount"));
    model->SetShowTotals(totalsRowCount.has_value() && *totalsRowCount > 0);

    model->SetHasAutoFilter(!root.GetElement(MainNs + "autoFilter").IsNull());

    LoadTableColumns(*model, root, diagnostics, options, sheetName);
    LoadTableStyleInfo(*model, root);

    return model;
}

}  // namespace

XmlDocument XlsxWorkbookTables::BuildTableDocument(
    const Core::ListObjectModel& model,
    int tableId)
{
    const std::string startAddress =
        Core::CellAddress(model.GetStartRow(), model.GetStartColumn()).ToString();
    const std::string endAddress =
        Core::CellAddress(model.GetEndRow(), model.GetEndColumn()).ToString();
    const std::string tableRef = startAddress + ":" + endAddress;

    auto tableElement = XmlElement::MakeElement(
        MainNs + "table",
        Attrs{
            {"xmlns:r", RelationshipNs.GetUri()},
            {"id", std::to_string(tableId)},
            {"name", model.GetName()},
            {"displayName", model.GetDisplayName()},
            {"ref", tableRef},
        },
        Children{});

    if (!model.GetShowHeaderRow()) {
        tableElement.SetAttribute("headerRowCount", "0");
    }

    if (model.GetShowTotals()) {
        tableElement.SetAttribute("totalsRowCount", "1");
    } else {
        tableElement.SetAttribute("totalsRowShown", "0");
    }

    if (!model.GetComment().empty()) {
        tableElement.SetAttribute("comment", model.GetComment());
    }

    if (model.GetHasAutoFilter() && model.GetShowHeaderRow()) {
        tableElement.AddChild(XmlElement::MakeElement(
            MainNs + "autoFilter",
            Attrs{{"ref", BuildAutoFilterRef(model)}},
            Children{}));
    }

    auto tableColumns = XmlElement::MakeElement(
        MainNs + "tableColumns",
        Attrs{{"count", std::to_string(model.GetColumns().size())}},
        Children{});

    for (const auto& column : model.GetColumns()) {
        if (column) {
            tableColumns.AddChild(BuildTableColumnElement(*column));
        }
    }
    tableElement.AddChild(std::move(tableColumns));

    auto tableStyleInfo = BuildTableStyleInfoElement(model);
    if (!tableStyleInfo.IsNull()) {
        tableElement.AddChild(std::move(tableStyleInfo));
    }

    return XmlDocument::Build(tableElement);
}

XmlElement XlsxWorkbookTables::BuildTablePartsElement(
    const std::vector<std::string>& tableRelIds)
{
    if (tableRelIds.empty()) {
        return XmlElement();
    }

    auto tablePartsElement = XmlElement::MakeElement(
        MainNs + "tableParts",
        Attrs{{"count", std::to_string(tableRelIds.size())}},
        Children{});

    for (const auto& rId : tableRelIds) {
        auto part = XmlElement::MakeElement(MainNs + "tablePart");
        part.SetAttribute(RelationshipNs + "id", rId);
        tablePartsElement.AddChild(std::move(part));
    }

    return tablePartsElement;
}

void XlsxWorkbookTables::LoadTables(
    Core::WorksheetModel& worksheetModel,
    const XmlElement& worksheetRoot,
    const ZipArchive& archive,
    std::string_view worksheetUri,
    LoadDiagnostics& diagnostics,
    const LoadOptions& options,
    std::string_view sheetName)
{
    worksheetModel.GetListObjects().clear();

    const auto tablePartsElement = worksheetRoot.GetElement(MainNs + "tableParts");
    if (tablePartsElement.IsNull()) {
        return;
    }

    const auto tableTargets = LoadWorksheetTableTargets(archive, worksheetUri);
    const auto tablePartElements = tablePartsElement.GetElements(MainNs + "tablePart");

    for (const auto& tablePartElement : tablePartElements) {
        auto rIdAttr = tablePartElement.GetAttribute(RelationshipNs + "id");
        if (rIdAttr.IsNull()) {
            rIdAttr = tablePartElement.GetAttribute("id");
        }
        if (rIdAttr.IsNull() || rIdAttr.GetValue().empty()) {
            continue;
        }

        const std::string& rId = rIdAttr.GetValue();
        const auto targetIt = tableTargets.find(ToLowerAscii(rId));
        if (targetIt == tableTargets.end()) {
            LoadIssue issue(
                "TBL-L002",
                DiagnosticSeverity::LossyRecoverable,
                "Table relationship '" + rId + "' could not be resolved and the table was dropped.",
                true,
                true);
            issue.SetSheetName(sheetName);
            XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
            continue;
        }

        const std::string& tableUri = targetIt->second;
        const auto tableEntry = XlsxWorkbookArchiveHelpers::GetEntry(archive, tableUri);
        if (tableEntry.IsNull()) {
            LoadIssue issue(
                "TBL-R001",
                DiagnosticSeverity::Recoverable,
                "Table part '" + tableUri + "' was not found and the table was skipped.",
                true);
            issue.SetSheetName(sheetName);
            XlsxWorkbookArchiveHelpers::AddIssue(diagnostics, options, issue);
            continue;
        }

        const auto tableDocument = XlsxWorkbookArchiveHelpers::LoadDocument(tableEntry);
        auto tableModel = LoadTableModel(tableDocument, diagnostics, options, sheetName);
        if (tableModel) {
            worksheetModel.GetListObjects().push_back(std::move(tableModel));
        }
    }
}

namespace {

int SubtotalFunctionCode(std::string_view fn) noexcept
{
    if (fn == "average") return 101;
    if (fn == "countNums") return 102;
    if (fn == "count") return 103;
    if (fn == "max") return 104;
    if (fn == "min") return 105;
    if (fn == "stdDev") return 107;
    if (fn == "sum") return 109;
    if (fn == "var") return 110;
    return 0;
}

std::string QualifyStructuredFormula(std::string_view rawFormula, std::string_view tableName)
{
    if (!rawFormula.empty() && rawFormula.front() == '=') {
        rawFormula.remove_prefix(1);
    }
    if (tableName.empty()) {
        return std::string(rawFormula);
    }

    std::string out;
    out.reserve(rawFormula.size() + tableName.size() * 2);
    for (std::size_t i = 0; i < rawFormula.size(); ++i) {
        if (rawFormula[i] == '[') {
            const bool alreadyQualified =
                i > 0 &&
                (std::isalnum(static_cast<unsigned char>(rawFormula[i - 1])) ||
                 rawFormula[i - 1] == '_' ||
                 rawFormula[i - 1] == '.' ||
                 rawFormula[i - 1] == '\'' ||
                 rawFormula[i - 1] == ']');
            if (!alreadyQualified) {
                out.append(tableName.data(), tableName.size());
            }
        }
        out.push_back(rawFormula[i]);
    }
    return out;
}

}  // namespace

std::vector<std::pair<Core::CellAddress, Core::CellRecord>>
XlsxWorkbookTables::CollectEffectiveCells(
    const Core::WorksheetModel& worksheet,
    const Core::StyleValue& workbookDefaultStyle)
{
    struct AddressHash {
        std::size_t operator()(const Core::CellAddress& a) const noexcept
        {
            return (static_cast<std::size_t>(a.GetRowIndex()) << 16) ^
                   static_cast<std::size_t>(a.GetColumnIndex());
        }
    };

    std::unordered_map<Core::CellAddress, Core::CellRecord, AddressHash> cellMap;
    cellMap.reserve(worksheet.GetCells().size() + worksheet.GetListObjects().size() * 8);

    for (const auto& [addr, rec] : worksheet.GetCells()) {
        if (XlsxWorkbookSerializerCommon::ShouldPersistCell(workbookDefaultStyle, rec)) {
            cellMap.emplace(addr, rec);
        }
    }

    auto isBlankContent = [](const Core::CellRecord& r) noexcept {
        return r.GetKind() == Core::CellValueKind::Blank && r.GetFormula().empty();
    };

    for (const auto& tablePtr : worksheet.GetListObjects()) {
        if (!tablePtr) {
            continue;
        }
        const auto& table = *tablePtr;
        const auto& cols = table.GetColumns();
        const std::string& tableName = !table.GetDisplayName().empty()
            ? table.GetDisplayName()
            : table.GetName();

        if (table.GetShowHeaderRow()) {
            const int headerRow = table.GetStartRow();
            for (std::size_t c = 0; c < cols.size(); ++c) {
                if (!cols[c] || cols[c]->GetName().empty()) {
                    continue;
                }
                const Core::CellAddress addr(headerRow, table.GetStartColumn() + static_cast<int>(c));
                auto& rec = cellMap[addr];
                if (isBlankContent(rec)) {
                    rec.SetKind(Core::CellValueKind::String);
                    rec.SetValue(CellValue(cols[c]->GetName()));
                    rec.SetIsExplicitlyStored(true);
                }
            }
        }

        if (table.GetShowTotals()) {
            const int totalsRow = table.GetEndRow();
            for (std::size_t c = 0; c < cols.size(); ++c) {
                if (!cols[c]) {
                    continue;
                }
                const Core::CellAddress addr(totalsRow, table.GetStartColumn() + static_cast<int>(c));
                const auto existingIt = cellMap.find(addr);
                if (existingIt != cellMap.end() && !isBlankContent(existingIt->second)) {
                    continue;
                }

                const std::string& fn = cols[c]->GetTotalsRowFunction();
                const int code = SubtotalFunctionCode(fn);
                if (code > 0 && !tableName.empty() && !cols[c]->GetName().empty()) {
                    auto& rec = cellMap[addr];
                    rec.SetFormula(
                        "SUBTOTAL(" + std::to_string(code) + "," +
                        tableName + "[" + cols[c]->GetName() + "])");
                    rec.SetIsExplicitlyStored(true);
                } else if (fn == "custom" && !cols[c]->GetTotalsRowFormula().empty()) {
                    auto& rec = cellMap[addr];
                    rec.SetFormula(QualifyStructuredFormula(cols[c]->GetTotalsRowFormula(), tableName));
                    rec.SetIsExplicitlyStored(true);
                } else if ((fn.empty() || fn == "none") && !cols[c]->GetTotalsRowLabel().empty()) {
                    auto& rec = cellMap[addr];
                    rec.SetKind(Core::CellValueKind::String);
                    rec.SetValue(CellValue(cols[c]->GetTotalsRowLabel()));
                    rec.SetIsExplicitlyStored(true);
                }
            }
        }
    }

    std::vector<std::pair<Core::CellAddress, Core::CellRecord>> ordered;
    ordered.reserve(cellMap.size());
    for (auto& kv : cellMap) {
        ordered.emplace_back(kv.first, std::move(kv.second));
    }
    std::sort(ordered.begin(), ordered.end(),
              [](const auto& l, const auto& r) {
                  if (l.first.GetRowIndex() != r.first.GetRowIndex()) {
                      return l.first.GetRowIndex() < r.first.GetRowIndex();
                  }
                  return l.first.GetColumnIndex() < r.first.GetColumnIndex();
              });
    return ordered;
}

}}  // namespace Aspose::Cells_FOSS
