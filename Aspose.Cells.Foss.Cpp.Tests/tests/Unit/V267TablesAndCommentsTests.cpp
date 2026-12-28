#include <gtest/gtest.h>

#include "Support/PackageTestSupport.h"
#include "Support/TestSupport.h"

#include "aspose/cells_foss/Cell.h"
#include "aspose/cells_foss/Cells.h"
#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/Comment.h"
#include "aspose/cells_foss/CommentCollection.h"
#include "aspose/cells_foss/DefinedNameCollection.h"
#include "aspose/cells_foss/Hyperlink.h"
#include "aspose/cells_foss/HyperlinkCollection.h"
#include "aspose/cells_foss/ListColumn.h"
#include "aspose/cells_foss/ListColumnCollection.h"
#include "aspose/cells_foss/ListObject.h"
#include "aspose/cells_foss/ListObjectCollection.h"
#include "aspose/cells_foss/LoadDiagnostics.h"
#include "aspose/cells_foss/LoadIssue.h"
#include "aspose/cells_foss/LoadOptions.h"
#include "aspose/cells_foss/TableStyleType.h"
#include "aspose/cells_foss/TotalsCalculation.h"
#include "aspose/cells_foss/Workbook.h"
#include "aspose/cells_foss/Worksheet.h"
#include "aspose/cells_foss/WorksheetCollection.h"
#include "aspose/cells_foss/XmlDocument.h"
#include "aspose/cells_foss/XmlElement.h"

#include <algorithm>
#include <cstddef>
#include <filesystem>
#include <map>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

namespace {

using namespace Aspose::Cells_FOSS;
using namespace Aspose::Cells_FOSS::Tests;

const XNamespace MainNs("http://schemas.openxmlformats.org/spreadsheetml/2006/main");
const XNamespace RelNs("http://schemas.openxmlformats.org/officeDocument/2006/relationships");
const XNamespace PkgRelNs("http://schemas.openxmlformats.org/package/2006/relationships");
const XNamespace ContentTypeNs("http://schemas.openxmlformats.org/package/2006/content-types");

constexpr const char* kMinimalRootRels =
    "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>"
    "</Relationships>";

constexpr const char* kHyperlinkRelType =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
constexpr const char* kTableRelType =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";
constexpr const char* kCommentsRelType =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
constexpr const char* kVmlDrawingRelType =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";

XmlElement LoadXmlRoot(const std::filesystem::path& packagePath, std::string_view entryPath)
{
    const std::string xmlText = Package::ReadEntryText(packagePath, entryPath);
    auto doc = XmlDocument::Load(StringToBytes(xmlText));
    EXPECT_FALSE(doc.IsNull()) << "Failed to parse XML entry: " << entryPath;
    return doc.GetRoot();
}

std::string LocalNameOf(const std::string& clarkName)
{
    const auto closeBrace = clarkName.rfind('}');
    return closeBrace == std::string::npos ? clarkName : clarkName.substr(closeBrace + 1);
}

std::vector<std::string> DirectChildLocalNames(const XmlElement& parent)
{
    std::vector<std::string> names;
    for (const auto& child : parent.GetChildNodes()) {
        if (!child.IsTextNode()) {
            names.push_back(LocalNameOf(child.GetName()));
        }
    }
    return names;
}

std::ptrdiff_t FindElementOrderIndex(const std::vector<std::string>& names, std::string_view target)
{
    const auto it = std::find(names.begin(), names.end(), target);
    return it == names.end() ? -1 : std::distance(names.begin(), it);
}

bool HasDiagnosticCode(const LoadDiagnostics& diagnostics, std::string_view code)
{
    for (const auto& issue : diagnostics.GetIssues()) {
        if (issue.GetCode() == code) {
            return true;
        }
    }
    return false;
}

std::map<std::string, std::string> BuildSingleSheetPackage(
    const std::string& sheetXml,
    const std::map<std::string, std::string>& extraEntries = {},
    const std::string& extraContentTypes = {})
{
    std::string contentTypes =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
        "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
        "<Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/>"
        "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
        "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
        + extraContentTypes
        + "</Types>";

    std::map<std::string, std::string> entries;
    entries["[Content_Types].xml"] = contentTypes;
    entries["_rels/.rels"] = kMinimalRootRels;
    entries["xl/workbook.xml"] =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
        "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>"
        "</workbook>";
    entries["xl/_rels/workbook.xml.rels"] =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
        "</Relationships>";
    entries["xl/worksheets/sheet1.xml"] = sheetXml;
    for (const auto& kv : extraEntries) {
        entries[kv.first] = kv.second;
    }
    return entries;
}

}  // namespace

TEST(V267TablesAndCommentsTests, TableCreationHeadersStylesTotalsRowAndNoHeaderRoundTrip)
{
    TempDir temp("v267-table-creation-styles-totals");
    const auto path = temp.Path("tables.xlsx");

    Workbook workbook;
    auto& sheet = workbook.GetWorksheets()[0];
    auto& cells = sheet.GetCells();

    cells["A1"].PutValue("Product");
    cells["B1"].PutValue("Category");
    cells["C1"].PutValue("Price");
    cells["D1"].PutValue("Quantity");
    for (int row = 1; row <= 4; ++row) {
        cells(row, 0).PutValue("Item " + std::to_string(row));
        cells(row, 1).PutValue("Hardware");
        cells(row, 2).PutValue(10.5 * row);
        cells(row, 3).PutValue(row * 2);
    }

    auto& tables = sheet.GetListObjects();
    const int idx0 = tables.Add("A1", "D5", true);
    ASSERT_EQ(0, idx0);
    ASSERT_EQ(1, tables.GetCount());

    auto table = tables[0];
    EXPECT_EQ("Table1", table.GetDisplayName());
    EXPECT_EQ(0, table.GetStartRow());
    EXPECT_EQ(0, table.GetStartColumn());
    EXPECT_EQ(4, table.GetEndRow());
    EXPECT_EQ(3, table.GetEndColumn());
    EXPECT_TRUE(table.GetShowHeaderRow());
    EXPECT_FALSE(table.GetShowTotals());

    // Case-insensitive lookup by DisplayName.
    EXPECT_EQ("Table1", tables["table1"].GetDisplayName());
    EXPECT_THROW(static_cast<void>(tables["DoesNotExist"]), CellsException);

    // Header cells populate ListColumns names.
    const auto cols = table.GetListColumns();
    ASSERT_EQ(4, cols.GetCount());
    EXPECT_EQ("Product", cols[0].GetName());
    EXPECT_EQ("Category", cols[1].GetName());
    EXPECT_EQ("Price", cols[2].GetName());
    EXPECT_EQ("Quantity", cols[3].GetName());

    // Built-in TableStyleType <-> TableStyleName and Custom style preservation.
    table.SetTableStyleType(TableStyleType::TableStyleMedium2);
    EXPECT_EQ(TableStyleType::TableStyleMedium2, table.GetTableStyleType());
    EXPECT_EQ("TableStyleMedium2", table.GetTableStyleName());

    table.SetTableStyleName("TableStyleDark11");
    EXPECT_EQ(TableStyleType::TableStyleDark11, table.GetTableStyleType());
    EXPECT_EQ("TableStyleDark11", table.GetTableStyleName());

    table.SetTableStyleName("CorporateBrandStyle");
    EXPECT_EQ(TableStyleType::Custom, table.GetTableStyleType());
    EXPECT_EQ("CorporateBrandStyle", table.GetTableStyleName());
    // Setting TableStyleType::Custom must preserve the existing custom style name.
    table.SetTableStyleType(TableStyleType::Custom);
    EXPECT_EQ(TableStyleType::Custom, table.GetTableStyleType());
    EXPECT_EQ("CorporateBrandStyle", table.GetTableStyleName());

    table.SetTableStyleType(TableStyleType::TableStyleMedium2);
    table.SetShowTableStyleFirstColumn(true);
    table.SetShowTableStyleLastColumn(true);
    table.SetShowTableStyleRowStripes(true);
    table.SetShowTableStyleColumnStripes(false);
    table.SetComment("Inventory summary table");

    // Toggling ShowTotals expands EndRow from 4 to 5 and restores on false.
    table.SetShowTotals(true);
    EXPECT_TRUE(table.GetShowTotals());
    EXPECT_EQ(5, table.GetEndRow());

    table.SetShowTotals(false);
    EXPECT_FALSE(table.GetShowTotals());
    EXPECT_EQ(4, table.GetEndRow());

    table.SetShowTotals(true);
    EXPECT_EQ(5, table.GetEndRow());

    // Second table with ShowHeaderRow = false and Custom style name.
    const int idx1 = tables.Add("F1", "G3", true);
    ASSERT_EQ(1, idx1);
    auto noHeaderTable = tables[idx1];
    noHeaderTable.SetDisplayName("RawGrid");
    noHeaderTable.SetShowHeaderRow(false);
    noHeaderTable.SetTableStyleName("CustomMinimalStyle");

    // Third table testing explicit RemoveAutoFilter / ShowAutoFilter.
    const int idx2 = tables.Add("I1", "J3", true);
    auto noFilterTable = tables[idx2];
    noFilterTable.SetDisplayName("NoFilterTable");
    noFilterTable.ShowAutoFilter();
    noFilterTable.RemoveAutoFilter();

    // Const worksheet accessors must compile and report identical counts.
    const Worksheet& constSheet = sheet;
    EXPECT_EQ(3, constSheet.GetListObjects().GetCount());

    workbook.Save(path.string());

    // Inspect xl/tables/table1.xml: ref="A1:D6", totalsRowCount="1", autoFilter excludes totals row ("A1:D5").
    {
        const auto table1Root = LoadXmlRoot(path, "xl/tables/table1.xml");
        EXPECT_EQ("A1:D6", table1Root.GetAttribute("ref").GetValue());
        EXPECT_EQ("1", table1Root.GetAttribute("totalsRowCount").GetValue());
        EXPECT_EQ("Inventory summary table", table1Root.GetAttribute("comment").GetValue());

        const auto autoFilter = table1Root.GetElement(MainNs + "autoFilter");
        ASSERT_FALSE(autoFilter.IsNull());
        EXPECT_EQ("A1:D5", autoFilter.GetAttribute("ref").GetValue());

        const auto styleInfo = table1Root.GetElement(MainNs + "tableStyleInfo");
        ASSERT_FALSE(styleInfo.IsNull());
        EXPECT_EQ("TableStyleMedium2", styleInfo.GetAttribute("name").GetValue());
        EXPECT_EQ("1", styleInfo.GetAttribute("showFirstColumn").GetValue());
        EXPECT_EQ("1", styleInfo.GetAttribute("showLastColumn").GetValue());
        EXPECT_EQ("1", styleInfo.GetAttribute("showRowStripes").GetValue());
        EXPECT_EQ("0", styleInfo.GetAttribute("showColumnStripes").GetValue());
    }

    // Inspect xl/tables/table2.xml: ShowHeaderRow == false emits headerRowCount="0" and omits <autoFilter>.
    {
        const auto table2Root = LoadXmlRoot(path, "xl/tables/table2.xml");
        EXPECT_EQ("0", table2Root.GetAttribute("headerRowCount").GetValue());
        EXPECT_TRUE(table2Root.GetElement(MainNs + "autoFilter").IsNull());
        const auto styleInfo = table2Root.GetElement(MainNs + "tableStyleInfo");
        ASSERT_FALSE(styleInfo.IsNull());
        EXPECT_EQ("CustomMinimalStyle", styleInfo.GetAttribute("name").GetValue());
    }

    // Inspect xl/tables/table3.xml: RemoveAutoFilter omits <autoFilter>.
    {
        const auto table3Root = LoadXmlRoot(path, "xl/tables/table3.xml");
        EXPECT_TRUE(table3Root.GetElement(MainNs + "autoFilter").IsNull());
    }

    // Reload and verify round-trip fidelity.
    Workbook loaded(path.string());
    const auto& loadedTables = loaded.GetWorksheets()[0].GetListObjects();
    ASSERT_EQ(3, loadedTables.GetCount());

    const auto loadedT1 = loadedTables[0];
    EXPECT_EQ("Table1", loadedT1.GetDisplayName());
    EXPECT_EQ("Inventory summary table", loadedT1.GetComment());
    EXPECT_EQ(0, loadedT1.GetStartRow());
    EXPECT_EQ(0, loadedT1.GetStartColumn());
    EXPECT_EQ(5, loadedT1.GetEndRow());
    EXPECT_EQ(3, loadedT1.GetEndColumn());
    EXPECT_TRUE(loadedT1.GetShowHeaderRow());
    EXPECT_TRUE(loadedT1.GetShowTotals());
    EXPECT_EQ(TableStyleType::TableStyleMedium2, loadedT1.GetTableStyleType());
    EXPECT_EQ("TableStyleMedium2", loadedT1.GetTableStyleName());
    EXPECT_TRUE(loadedT1.GetShowTableStyleFirstColumn());
    EXPECT_TRUE(loadedT1.GetShowTableStyleLastColumn());
    EXPECT_TRUE(loadedT1.GetShowTableStyleRowStripes());
    EXPECT_FALSE(loadedT1.GetShowTableStyleColumnStripes());
    ASSERT_EQ(4, loadedT1.GetListColumns().GetCount());
    EXPECT_EQ("Product", loadedT1.GetListColumns()[0].GetName());
    EXPECT_EQ("Quantity", loadedT1.GetListColumns()[3].GetName());

    const auto loadedT2 = loadedTables["RawGrid"];
    EXPECT_FALSE(loadedT2.GetShowHeaderRow());
    EXPECT_EQ(TableStyleType::Custom, loadedT2.GetTableStyleType());
    EXPECT_EQ("CustomMinimalStyle", loadedT2.GetTableStyleName());
}

TEST(V267TablesAndCommentsTests, TableResizeOverlapConvertToRangeAndHandleLifetime)
{
    Workbook workbook;
    auto& sheet = workbook.GetWorksheets()[0];
    auto& cells = sheet.GetCells();
    auto& tables = sheet.GetListObjects();

    cells["A1"].PutValue("Alpha");
    cells["B1"].PutValue("Beta");
    cells["C1"].PutValue("Gamma");
    cells["A2"].PutValue(101);
    cells["B2"].PutValue(202);

    const int firstIdx = tables.Add(0, 0, 2, 1, true);
    const int secondIdx = tables.Add(0, 3, 2, 4, true);
    ASSERT_EQ(0, firstIdx);
    ASSERT_EQ(1, secondIdx);

    // Overlapping Add must throw.
    EXPECT_THROW(tables.Add("B2", "C4", true), CellsException);

    // Resize overlapping another table must throw and preserve existing bounds.
    auto first = tables[0];
    EXPECT_THROW(first.Resize(0, 0, 2, 3, true), CellsException);
    EXPECT_EQ(1, first.GetEndColumn());

    // Valid Resize rebuilds columns from header cells.
    first.Resize(0, 0, 4, 2, true);
    EXPECT_EQ(4, first.GetEndRow());
    EXPECT_EQ(2, first.GetEndColumn());
    ASSERT_EQ(3, first.GetListColumns().GetCount());
    EXPECT_EQ("Alpha", first.GetListColumns()[0].GetName());
    EXPECT_EQ("Beta", first.GetListColumns()[1].GetName());
    EXPECT_EQ("Gamma", first.GetListColumns()[2].GetName());

    // ConvertToRange removes the table idempotently while leaving cell values intact.
    first.ConvertToRange();
    EXPECT_EQ(1, tables.GetCount());
    EXPECT_NO_THROW(first.ConvertToRange());
    EXPECT_EQ(1, tables.GetCount());
    EXPECT_EQ("Alpha", cells["A1"].GetStringValue());
    EXPECT_DOUBLE_EQ(101.0, cells["A2"].GetValue().AsDouble());

    // Handle lifetime safety across 20 Add reallocations and RemoveAt(0).
    tables.Clear();
    EXPECT_EQ(0, tables.GetCount());

    cells["A1"].PutValue("KeepCol0");
    cells["A4"].PutValue("KeepCol1");
    tables.Add(0, 0, 1, 1, true);  // Table 0
    tables.Add(3, 0, 4, 1, true);  // Table 1

    ListObject handle0 = tables[0];
    ListColumn col0Handle = handle0.GetListColumns()[0];
    ListObject handle1 = tables[1];
    ListColumn col1Handle = handle1.GetListColumns()[0];

    for (int i = 0; i < 20; ++i) {
        const int baseRow = 6 + i * 3;
        tables.Add(baseRow, 0, baseRow + 1, 1, true);
    }
    ASSERT_EQ(22, tables.GetCount());

    // Both handles must remain valid after vector growth.
    EXPECT_EQ("KeepCol0", col0Handle.GetName());
    EXPECT_EQ("KeepCol1", col1Handle.GetName());
    handle1.SetComment("SurvivedRealloc");
    col1Handle.SetName("RenamedAfterRealloc");
    EXPECT_EQ("SurvivedRealloc", tables[1].GetComment());
    EXPECT_EQ("RenamedAfterRealloc", tables[1].GetListColumns()[0].GetName());

    // Remove table 0: handle1 stays bound to its model (now at index 0);
    // mutating detached handle0/col0Handle must be memory-safe and not corrupt neighbors.
    tables.RemoveAt(0);
    ASSERT_EQ(21, tables.GetCount());

    handle0.SetComment("DetachedTableMutation");
    col0Handle.SetName("DetachedColMutation");

    EXPECT_EQ("SurvivedRealloc", tables[0].GetComment());
    EXPECT_EQ("RenamedAfterRealloc", tables[0].GetListColumns()[0].GetName());
    EXPECT_EQ("SurvivedRealloc", handle1.GetComment());
    EXPECT_EQ("RenamedAfterRealloc", col1Handle.GetName());
}

TEST(V267TablesAndCommentsTests, TableWorkbookWideUniqueDisplayNameAndNumbering)
{
    Workbook workbook;
    auto& sheet1 = workbook.GetWorksheets()[0];
    const int sheet2Idx = workbook.GetWorksheets().Add("Sheet2");
    auto& sheet2 = workbook.GetWorksheets()[sheet2Idx];

    auto& tables1 = sheet1.GetListObjects();
    tables1.Add("A1", "B2", true);
    tables1.Add("D1", "E2", true);
    ASSERT_EQ(2, tables1.GetCount());
    EXPECT_EQ("Table1", tables1[0].GetDisplayName());
    EXPECT_EQ("Table2", tables1[1].GetDisplayName());

    // Delete Table1 (leaving Table2), then Add -> must succeed without throwing and reuse "Table1".
    tables1.RemoveAt(0);
    ASSERT_EQ(1, tables1.GetCount());
    EXPECT_EQ("Table2", tables1[0].GetDisplayName());

    const int readdedIdx = tables1.Add("A4", "B5", true);
    EXPECT_EQ("Table1", tables1[readdedIdx].GetDisplayName());

    // Adding a table on Sheet2 must allocate workbook-wide unique "Table3" (not duplicate "Table1").
    auto& tables2 = sheet2.GetListObjects();
    const int s2Idx = tables2.Add("A1", "B2", true);
    EXPECT_EQ("Table3", tables2[s2Idx].GetDisplayName());

    // DisplayName validation rules.
    auto t2 = tables2[s2Idx];
    EXPECT_THROW(t2.SetDisplayName(""), CellsException);
    EXPECT_THROW(t2.SetDisplayName("1Table"), CellsException);
    EXPECT_THROW(t2.SetDisplayName("Sales Table"), CellsException);

    // Cross-worksheet duplicate (case-insensitive) must throw.
    EXPECT_THROW(t2.SetDisplayName("table2"), CellsException);
    EXPECT_THROW(t2.SetDisplayName("TABLE1"), CellsException);

    // Collision with an existing DefinedName (case-insensitive) must throw.
    workbook.GetDefinedNames().Add("QuarterlyBudget", "Sheet1!$A$1:$B$2");
    EXPECT_THROW(t2.SetDisplayName("QuarterlyBudget"), CellsException);
    EXPECT_THROW(t2.SetDisplayName("quarterlybudget"), CellsException);

    // Valid unique name succeeds, and re-assigning own name (including different case) succeeds.
    EXPECT_NO_THROW(t2.SetDisplayName("Sales_2026"));
    EXPECT_EQ("Sales_2026", t2.GetDisplayName());
    EXPECT_NO_THROW(t2.SetDisplayName("sales_2026"));
    EXPECT_EQ("sales_2026", t2.GetDisplayName());
}

TEST(V267TablesAndCommentsTests, TableTotalsRowFormulaElementSpecLegacyCompatAndCalculatedFormula)
{
    TempDir temp("v267-table-totals-formula");

    // Part 1: Programmatic write emits <totalsRowFormula> as a child element, NOT an attribute.
    {
        const auto outPath = temp.Path("programmatic-totals.xlsx");
        Workbook workbook;
        auto& sheet = workbook.GetWorksheets()[0];
        auto& cells = sheet.GetCells();
        cells["A1"].PutValue("Item");
        cells["B1"].PutValue("Amount");
        cells["C1"].PutValue("Qty");
        cells["A2"].PutValue("Widget");
        cells["B2"].PutValue(50.0);
        cells["C2"].PutValue(3);

        auto& tables = sheet.GetListObjects();
        auto table = tables[tables.Add("A1", "C3", true)];
        table.SetDisplayName("Sales");
        table.SetShowTotals(true);

        auto cols = table.GetListColumns();
        ASSERT_EQ(3, cols.GetCount());
        EXPECT_THROW(cols[0].SetName(""), CellsException);

        cols[0].SetTotalsCalculation(TotalsCalculation::None);
        cols[0].SetTotalsRowLabel("Grand Total");

        cols[1].SetTotalsCalculation(TotalsCalculation::Custom);
        cols[1].SetTotalsRowFormula("SUM(Sales[Amount])");

        cols[2].SetTotalsCalculation(TotalsCalculation::Sum);

        workbook.Save(outPath.string());

        const auto tableRoot = LoadXmlRoot(outPath, "xl/tables/table1.xml");
        const auto tableCols = tableRoot.GetElement(MainNs + "tableColumns").GetElements(MainNs + "tableColumn");
        ASSERT_EQ(3u, tableCols.size());

        EXPECT_EQ("Grand Total", tableCols[0].GetAttribute("totalsRowLabel").GetValue());

        EXPECT_EQ("custom", tableCols[1].GetAttribute("totalsRowFunction").GetValue());
        EXPECT_TRUE(tableCols[1].GetAttribute("totalsRowFormula").IsNull())
            << "totalsRowFormula must be written as a child element per OOXML spec, not an attribute.";
        const auto formulaChild = tableCols[1].GetElement(MainNs + "totalsRowFormula");
        ASSERT_FALSE(formulaChild.IsNull());
        EXPECT_EQ("SUM(Sales[Amount])", formulaChild.GetValue());

        EXPECT_EQ("sum", tableCols[2].GetAttribute("totalsRowFunction").GetValue());

        Workbook reloaded(outPath.string());
        const auto rCols = reloaded.GetWorksheets()[0].GetListObjects()[0].GetListColumns();
        ASSERT_EQ(3, rCols.GetCount());
        EXPECT_EQ(TotalsCalculation::None, rCols[0].GetTotalsCalculation());
        EXPECT_EQ("Grand Total", rCols[0].GetTotalsRowLabel());
        EXPECT_EQ(TotalsCalculation::Custom, rCols[1].GetTotalsCalculation());
        EXPECT_EQ("SUM(Sales[Amount])", rCols[1].GetTotalsRowFormula());
        EXPECT_EQ(TotalsCalculation::Sum, rCols[2].GetTotalsCalculation());
    }

    // Part 2: Read both .NET 26.7 legacy attribute AND OOXML child element + preserve <calculatedColumnFormula>.
    {
        const auto inPath = temp.Path("legacy-and-calc-in.xlsx");
        const auto outPath = temp.Path("legacy-and-calc-out.xlsx");

        const std::string sheetXml =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
            "<sheetData>"
            "<row r=\"1\">"
            "<c r=\"A1\" t=\"inlineStr\"><is><t>X</t></is></c>"
            "<c r=\"B1\" t=\"inlineStr\"><is><t>Price</t></is></c>"
            "<c r=\"C1\" t=\"inlineStr\"><is><t>Total</t></is></c>"
            "</row>"
            "<row r=\"2\"><c r=\"A2\"><v>10</v></c><c r=\"B2\"><v>5</v></c><c r=\"C2\"><v>50</v></c></row>"
            "<row r=\"3\"><c r=\"A3\"><v>20</v></c><c r=\"B3\"><v>5</v></c><c r=\"C3\"><v>100</v></c></row>"
            "</sheetData>"
            "<tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts>"
            "</worksheet>";

        const std::string sheetRels =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\" Target=\"../tables/table1.xml\"/>"
            "</Relationships>";

        const std::string tableXml =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
            "id=\"1\" name=\"T\" displayName=\"T\" ref=\"A1:C4\" totalsRowCount=\"1\">"
            "<autoFilter ref=\"A1:C3\"/>"
            "<tableColumns count=\"3\">"
            "<tableColumn id=\"1\" name=\"X\" totalsRowFunction=\"custom\" totalsRowFormula=\"AVERAGE(T[X])\"/>"
            "<tableColumn id=\"2\" name=\"Price\"/>"
            "<tableColumn id=\"3\" name=\"Total\" totalsRowFunction=\"custom\">"
            "<calculatedColumnFormula>[Qty]*[Price]</calculatedColumnFormula>"
            "<totalsRowFormula>SUM(T[Total])</totalsRowFormula>"
            "</tableColumn>"
            "</tableColumns>"
            "<tableStyleInfo name=\"TableStyleMedium2\" showFirstColumn=\"0\" showLastColumn=\"0\" showRowStripes=\"1\" showColumnStripes=\"0\"/>"
            "</table>";

        Package::CreatePackage(
            inPath,
            BuildSingleSheetPackage(
                sheetXml,
                {
                    {"xl/worksheets/_rels/sheet1.xml.rels", sheetRels},
                    {"xl/tables/table1.xml", tableXml},
                },
                "<Override PartName=\"/xl/tables/table1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml\"/>"));

        Workbook loaded(inPath.string());
        ASSERT_EQ(1, loaded.GetWorksheets()[0].GetListObjects().GetCount());
        const auto cols = loaded.GetWorksheets()[0].GetListObjects()[0].GetListColumns();
        ASSERT_EQ(3, cols.GetCount());
        EXPECT_EQ(TotalsCalculation::Custom, cols[0].GetTotalsCalculation());
        EXPECT_EQ("AVERAGE(T[X])", cols[0].GetTotalsRowFormula());
        EXPECT_EQ(TotalsCalculation::Custom, cols[2].GetTotalsCalculation());
        EXPECT_EQ("SUM(T[Total])", cols[2].GetTotalsRowFormula());

        loaded.Save(outPath.string());

        const auto savedTableRoot = LoadXmlRoot(outPath, "xl/tables/table1.xml");
        const auto savedCols = savedTableRoot.GetElement(MainNs + "tableColumns").GetElements(MainNs + "tableColumn");
        ASSERT_EQ(3u, savedCols.size());

        // Legacy attribute must be upgraded to child <totalsRowFormula> on save.
        EXPECT_TRUE(savedCols[0].GetAttribute("totalsRowFormula").IsNull());
        const auto savedFormula0 = savedCols[0].GetElement(MainNs + "totalsRowFormula");
        ASSERT_FALSE(savedFormula0.IsNull());
        EXPECT_EQ("AVERAGE(T[X])", savedFormula0.GetValue());

        // Column 3 must preserve <calculatedColumnFormula> before <totalsRowFormula>.
        EXPECT_TRUE(savedCols[2].GetAttribute("totalsRowFormula").IsNull());
        const auto calcElem = savedCols[2].GetElement(MainNs + "calculatedColumnFormula");
        const auto savedFormula2 = savedCols[2].GetElement(MainNs + "totalsRowFormula");
        ASSERT_FALSE(calcElem.IsNull());
        ASSERT_FALSE(savedFormula2.IsNull());
        EXPECT_EQ("[Qty]*[Price]", calcElem.GetValue());
        EXPECT_EQ("SUM(T[Total])", savedFormula2.GetValue());

        const auto col2ChildOrder = DirectChildLocalNames(savedCols[2]);
        EXPECT_LT(
            FindElementOrderIndex(col2ChildOrder, "calculatedColumnFormula"),
            FindElementOrderIndex(col2ChildOrder, "totalsRowFormula"));
    }
}

TEST(V267TablesAndCommentsTests, CommentCrudMultilinePreserveHighRowAndHandleLifetime)
{
    TempDir temp("v267-comments-crud-highrow");
    const auto path = temp.Path("comments.xlsx");

    // UTF-8 byte literal avoids host codepage differences on MSVC without /utf-8.
    const std::string utf8MultilineNote = "  Leading space\nLine 2: \xE6\xB5\x8B\xE8\xAF\x95\nTrailing  ";

    {
        Workbook workbook;
        auto& sheet = workbook.GetWorksheets()[0];
        auto& comments = sheet.GetComments();

        Comment cA2 = comments.Add(1, 0);
        EXPECT_EQ(1, cA2.GetRow());
        EXPECT_EQ(0, cA2.GetColumn());
        cA2.SetAuthor("Alice");
        cA2.SetNote(utf8MultilineNote);
        cA2.SetIsVisible(true);
        cA2.SetWidth(240);
        cA2.SetHeight(120);

        Comment cC5 = comments.Add("C5");
        EXPECT_EQ(4, cC5.GetRow());
        EXPECT_EQ(2, cC5.GetColumn());
        cC5.SetAuthor("Bob");
        cC5.SetNote("Simple hidden note");
        cC5.SetIsVisible(false);
        cC5.SetWidth(160);
        cC5.SetHeight(80);

        // Row index 2999 (> 2048) tests 64-bit VML key ((int64_t)row << 20) on Windows where long is 32-bit.
        Comment cHigh = comments.Add("B3000");
        EXPECT_EQ(2999, cHigh.GetRow());
        EXPECT_EQ(1, cHigh.GetColumn());
        cHigh.SetAuthor("HighRowUser");
        cHigh.SetNote("Row 3000 annotation");
        cHigh.SetIsVisible(true);
        cHigh.SetWidth(300);
        cHigh.SetHeight(140);

        ASSERT_EQ(3, comments.GetCount());
        const Worksheet& constSheet = sheet;
        EXPECT_EQ(3, constSheet.GetComments().GetCount());

        // Optional A1 lookup hit vs miss.
        const std::optional<Comment> foundA2 = comments["A2"];
        ASSERT_TRUE(foundA2.has_value());
        EXPECT_EQ("Alice", foundA2->GetAuthor());
        EXPECT_EQ(std::nullopt, comments["Z99"]);
        EXPECT_EQ(std::nullopt, comments["NotACell"]);

        // Validation and safe no-op checks.
        EXPECT_THROW(comments.Add("A2"), CellsException);
        EXPECT_THROW(comments.Add(1, 0), CellsException);
        EXPECT_THROW(comments.Add(-1, 0), CellsException);
        EXPECT_THROW(comments.Add(0, -1), CellsException);
        EXPECT_THROW(comments.Add("999"), CellsException);
        EXPECT_THROW(cA2.SetWidth(0), CellsException);
        EXPECT_THROW(cA2.SetWidth(-10), CellsException);
        EXPECT_THROW(cA2.SetHeight(0), CellsException);
        EXPECT_THROW(cA2.SetHeight(-5), CellsException);
        EXPECT_THROW(comments.RemoveAt(-1), CellsException);
        EXPECT_THROW(comments.RemoveAt(99), CellsException);
        EXPECT_NO_THROW(comments.RemoveAt("Z99"));
        EXPECT_EQ(3, comments.GetCount());

        workbook.Save(path.string());
    }

    // Verify xml:space="preserve" is emitted on the leading-space/multiline note in xl/comments1.xml.
    {
        const std::string rawComments = Package::ReadEntryText(path, "xl/comments1.xml");
        EXPECT_TRUE(Contains(rawComments, "xml:space=\"preserve\""));

        const auto commentsRoot = LoadXmlRoot(path, "xl/comments1.xml");
        const auto commentElems = commentsRoot.GetElement(MainNs + "commentList").GetElements(MainNs + "comment");
        ASSERT_EQ(3u, commentElems.size());

        XmlElement a2Comment;
        for (const auto& elem : commentElems) {
            if (elem.GetAttribute("ref").GetValue() == "A2") {
                a2Comment = elem;
                break;
            }
        }
        ASSERT_FALSE(a2Comment.IsNull());
        const auto tElem = a2Comment.GetElement(MainNs + "text").GetElement(MainNs + "r").GetElement(MainNs + "t");
        ASSERT_FALSE(tElem.IsNull());
        const auto spaceAttr = tElem.GetAttribute(XNamespace::Xml + "space");
        ASSERT_FALSE(spaceAttr.IsNull());
        EXPECT_EQ("preserve", spaceAttr.GetValue());
        EXPECT_EQ(utf8MultilineNote, tElem.GetValue());
    }

    // Reload and verify all 3 comments (including row 3000 VML dimensions & visibility) round-trip.
    {
        Workbook loaded(path.string());
        const auto& comments = loaded.GetWorksheets()[0].GetComments();
        ASSERT_EQ(3, comments.GetCount());

        const auto a2 = comments["A2"];
        ASSERT_TRUE(a2.has_value());
        EXPECT_EQ("Alice", a2->GetAuthor());
        EXPECT_EQ(utf8MultilineNote, a2->GetNote());
        EXPECT_TRUE(a2->GetIsVisible());
        EXPECT_EQ(240, a2->GetWidth());
        EXPECT_EQ(120, a2->GetHeight());

        const auto c5 = comments["C5"];
        ASSERT_TRUE(c5.has_value());
        EXPECT_EQ("Bob", c5->GetAuthor());
        EXPECT_EQ("Simple hidden note", c5->GetNote());
        EXPECT_FALSE(c5->GetIsVisible());
        EXPECT_EQ(160, c5->GetWidth());
        EXPECT_EQ(80, c5->GetHeight());

        const auto high = comments["B3000"];
        ASSERT_TRUE(high.has_value());
        EXPECT_EQ(2999, high->GetRow());
        EXPECT_EQ(1, high->GetColumn());
        EXPECT_EQ("HighRowUser", high->GetAuthor());
        EXPECT_EQ("Row 3000 annotation", high->GetNote());
        EXPECT_TRUE(high->GetIsVisible());
        EXPECT_EQ(300, high->GetWidth());
        EXPECT_EQ(140, high->GetHeight());
    }

    // Handle lifetime stability across 32 Add calls and RemoveAt(0).
    {
        Workbook wb;
        auto& comments = wb.GetWorksheets()[0].GetComments();

        Comment h0 = comments.Add(0, 0);
        h0.SetNote("Comment0");
        Comment h1 = comments.Add(1, 0);
        h1.SetNote("Comment1");

        for (int i = 0; i < 32; ++i) {
            Comment extra = comments.Add(2 + i, 0);
            extra.SetNote("Extra" + std::to_string(i));
        }
        ASSERT_EQ(34, comments.GetCount());

        // Handles remain valid after reallocations.
        h1.SetNote("UpdatedComment1");
        EXPECT_EQ("UpdatedComment1", comments[1].GetNote());
        ASSERT_TRUE(comments["A2"].has_value());
        EXPECT_EQ("UpdatedComment1", comments["A2"]->GetNote());

        // RemoveAt(0): h1 still tracks A2; mutating detached h0 must not corrupt new index 0.
        comments.RemoveAt(0);
        ASSERT_EQ(33, comments.GetCount());
        h0.SetNote("DetachedMutation");
        EXPECT_EQ("UpdatedComment1", comments[0].GetNote());
        EXPECT_EQ("UpdatedComment1", h1.GetNote());

        comments.Clear();
        EXPECT_EQ(0, comments.GetCount());
    }
}

TEST(V267TablesAndCommentsTests, CommentRealExcelSingleQuotedVmlAndBomSelectivePatchRoundTrip)
{
    TempDir temp("v267-excel-single-quote-vml");
    const auto inPath = temp.Path("excel-vml-in.xlsx");
    const auto outPath = temp.Path("excel-vml-out.xlsx");

    const std::string sheetXml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
        "<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>"
        "<legacyDrawing r:id=\"rId2\"/>"
        "</worksheet>";

    const std::string sheetRels =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments1.xml\"/>"
        "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/vmlDrawing1.vml\"/>"
        "</Relationships>";

    const std::string commentsXml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
        "<authors><author>ExcelAuthor</author></authors>"
        "<commentList>"
        "<comment ref=\"A1\" authorId=\"0\"><text><r><t>First Excel note</t></r></text></comment>"
        "<comment ref=\"B2\" authorId=\"0\"><text><r><t>Second Excel note</t></r></text></comment>"
        "</commentList>"
        "</comments>";

    // UTF-8 BOM + real Desktop Excel single-quoted style='...' attributes.
    const std::string vmlWithBom =
        std::string("\xEF\xBB\xBF")
        + "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" "
          "xmlns:o=\"urn:schemas-microsoft-com:office:office\" "
          "xmlns:x=\"urn:schemas-microsoft-com:office:excel\">"
          "<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout>"
          "<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\">"
          "<v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/>"
          "</v:shapetype>"
          "<v:shape id=\"_x0000_s1025\" type=\"#_x0000_t202\" "
          "style='position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:240pt;height:120pt;z-index:1;visibility:visible' "
          "fillcolor=\"#ffffe1\" o:insetmode=\"auto\">"
          "<v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/>"
          "<v:path o:connecttype=\"none\"/><v:textbox style='mso-direction-alt:auto'><div style='text-align:left'></div></v:textbox>"
          "<x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/>"
          "<x:Anchor>1, 15, 0, 2, 4, 15, 5, 16</x:Anchor><x:AutoFill>False</x:AutoFill>"
          "<x:Row>0</x:Row><x:Column>0</x:Column><x:Visible/></x:ClientData></v:shape>"
          "<v:shape id=\"_x0000_s1026\" type=\"#_x0000_t202\" "
          "style='position:absolute;width:108pt;height:56.25pt;z-index:2' "
          "fillcolor=\"#ffffe1\" o:insetmode=\"auto\">"
          "<v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/>"
          "<v:path o:connecttype=\"none\"/><v:textbox style='mso-direction-alt:auto'><div style='text-align:left'></div></v:textbox>"
          "<x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/>"
          "<x:Anchor>2, 15, 1, 2, 5, 15, 6, 16</x:Anchor><x:AutoFill>False</x:AutoFill>"
          "<x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>"
          "</xml>";

    Package::CreatePackage(
        inPath,
        BuildSingleSheetPackage(
            sheetXml,
            {
                {"xl/worksheets/_rels/sheet1.xml.rels", sheetRels},
                {"xl/comments1.xml", commentsXml},
                {"xl/drawings/vmlDrawing1.vml", vmlWithBom},
            },
            "<Override PartName=\"/xl/comments1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml\"/>"));

    Workbook loaded(inPath.string());
    auto& comments = loaded.GetWorksheets()[0].GetComments();
    ASSERT_EQ(2, comments.GetCount());

    auto a1 = comments["A1"];
    auto b2 = comments["B2"];
    ASSERT_TRUE(a1.has_value());
    ASSERT_TRUE(b2.has_value());

    // 240pt / 0.75 = 320px, 120pt / 0.75 = 160px; 108pt / 0.75 = 144px, 56.25pt / 0.75 = 75px.
    EXPECT_EQ(320, a1->GetWidth());
    EXPECT_EQ(160, a1->GetHeight());
    EXPECT_TRUE(a1->GetIsVisible());
    EXPECT_EQ("First Excel note", a1->GetNote());

    EXPECT_EQ(144, b2->GetWidth());
    EXPECT_EQ(75, b2->GetHeight());
    EXPECT_FALSE(b2->GetIsVisible());
    EXPECT_EQ("Second Excel note", b2->GetNote());

    // Mutate A1 only; leave B2 untouched.
    a1->SetWidth(200);
    a1->SetIsVisible(false);

    loaded.Save(outPath.string());

    Workbook reloaded(outPath.string());
    const auto& reloadedComments = reloaded.GetWorksheets()[0].GetComments();
    ASSERT_EQ(2, reloadedComments.GetCount());

    const auto reloadedA1 = reloadedComments["A1"];
    const auto reloadedB2 = reloadedComments["B2"];
    ASSERT_TRUE(reloadedA1.has_value());
    ASSERT_TRUE(reloadedB2.has_value());

    EXPECT_EQ(200, reloadedA1->GetWidth());
    EXPECT_EQ(160, reloadedA1->GetHeight());
    EXPECT_FALSE(reloadedA1->GetIsVisible());

    EXPECT_EQ(144, reloadedB2->GetWidth());
    EXPECT_EQ(75, reloadedB2->GetHeight());
    EXPECT_FALSE(reloadedB2->GetIsVisible());
}

TEST(V267TablesAndCommentsTests, CombinedWorksheetHyperlinksTablesCommentsRIdsXsdOrderAndContentTypes)
{
    TempDir temp("v267-combined-sheet-rels-order");
    const auto path = temp.Path("combined.xlsx");

    Workbook workbook;
    auto& sheet = workbook.GetWorksheets()[0];
    auto& cells = sheet.GetCells();

    // 2 external hyperlinks + 1 internal (SubAddress-only) hyperlink.
    cells["A1"].PutValue("Ext1");
    cells["A2"].PutValue("Ext2");
    cells["A3"].PutValue("Internal");
    sheet.GetHyperlinks().Add("A1", 1, 1, "https://example.com/one");
    sheet.GetHyperlinks().Add("A2", 1, 1, "https://example.com/two");
    sheet.GetHyperlinks().Add("A3", 1, 1, "#Sheet1!A1");

    // 2 tables.
    cells["C1"].PutValue("ColA");
    cells["D1"].PutValue("ColB");
    cells["F1"].PutValue("ColX");
    cells["G1"].PutValue("ColY");
    sheet.GetListObjects().Add("C1", "D3", true);
    sheet.GetListObjects().Add("F1", "G3", true);

    // 2 comments.
    auto c1 = sheet.GetComments().Add("A5");
    c1.SetAuthor("Reviewer");
    c1.SetNote("Note 1");
    auto c2 = sheet.GetComments().Add("B6");
    c2.SetAuthor("Reviewer");
    c2.SetNote("Note 2");

    workbook.Save(path.string());

    // 1. Verify xl/worksheets/_rels/sheet1.xml.rels has exact contiguous rId1..rId6.
    {
        const auto relsRoot = LoadXmlRoot(path, "xl/worksheets/_rels/sheet1.xml.rels");
        const auto rels = relsRoot.GetElements(PkgRelNs + "Relationship");
        ASSERT_EQ(6u, rels.size()) << "Internal hyperlink must NOT consume a relationship Id.";

        struct RelRecord {
            std::string type;
            std::string target;
            std::string targetMode;
        };
        std::map<std::string, RelRecord> relMap;
        for (const auto& rel : rels) {
            const auto id = rel.GetAttribute("Id").GetValue();
            relMap[id] = RelRecord{
                rel.GetAttribute("Type").GetValue(),
                rel.GetAttribute("Target").GetValue(),
                rel.GetAttribute("TargetMode").IsNull() ? std::string() : rel.GetAttribute("TargetMode").GetValue(),
            };
        }

        ASSERT_EQ(6u, relMap.size());
        EXPECT_EQ(kHyperlinkRelType, relMap["rId1"].type);
        EXPECT_EQ("https://example.com/one", relMap["rId1"].target);
        EXPECT_EQ("External", relMap["rId1"].targetMode);

        EXPECT_EQ(kHyperlinkRelType, relMap["rId2"].type);
        EXPECT_EQ("https://example.com/two", relMap["rId2"].target);
        EXPECT_EQ("External", relMap["rId2"].targetMode);

        EXPECT_EQ(kTableRelType, relMap["rId3"].type);
        EXPECT_EQ("../tables/table1.xml", relMap["rId3"].target);

        EXPECT_EQ(kTableRelType, relMap["rId4"].type);
        EXPECT_EQ("../tables/table2.xml", relMap["rId4"].target);

        EXPECT_EQ(kCommentsRelType, relMap["rId5"].type);
        EXPECT_EQ("../comments1.xml", relMap["rId5"].target);

        EXPECT_EQ(kVmlDrawingRelType, relMap["rId6"].type);
        EXPECT_EQ("../drawings/vmlDrawing1.vml", relMap["rId6"].target);
    }

    // 2. Verify xl/worksheets/sheet1.xml element order and r:id bindings.
    {
        const auto wsRoot = LoadXmlRoot(path, "xl/worksheets/sheet1.xml");
        const auto order = DirectChildLocalNames(wsRoot);

        const auto idxHyperlinks = FindElementOrderIndex(order, "hyperlinks");
        const auto idxLegacyDrawing = FindElementOrderIndex(order, "legacyDrawing");
        const auto idxTableParts = FindElementOrderIndex(order, "tableParts");
        ASSERT_GE(idxHyperlinks, 0);
        ASSERT_GE(idxLegacyDrawing, 0);
        ASSERT_GE(idxTableParts, 0);
        EXPECT_LT(idxHyperlinks, idxLegacyDrawing);
        EXPECT_LT(idxLegacyDrawing, idxTableParts);

        // Internal hyperlink on A3 has location="Sheet1!A1" and no r:id.
        const auto hyperlinkElems = wsRoot.GetElement(MainNs + "hyperlinks").GetElements(MainNs + "hyperlink");
        ASSERT_EQ(3u, hyperlinkElems.size());
        EXPECT_EQ("rId1", hyperlinkElems[0].GetAttribute(RelNs + "id").GetValue());
        EXPECT_EQ("rId2", hyperlinkElems[1].GetAttribute(RelNs + "id").GetValue());
        EXPECT_TRUE(hyperlinkElems[2].GetAttribute(RelNs + "id").IsNull());
        EXPECT_EQ("Sheet1!A1", hyperlinkElems[2].GetAttribute("location").GetValue());

        const auto legacyDrawing = wsRoot.GetElement(MainNs + "legacyDrawing");
        ASSERT_FALSE(legacyDrawing.IsNull());
        EXPECT_EQ("rId6", legacyDrawing.GetAttribute(RelNs + "id").GetValue());

        const auto tableParts = wsRoot.GetElement(MainNs + "tableParts");
        ASSERT_FALSE(tableParts.IsNull());
        EXPECT_EQ("2", tableParts.GetAttribute("count").GetValue());
        const auto parts = tableParts.GetElements(MainNs + "tablePart");
        ASSERT_EQ(2u, parts.size());
        EXPECT_EQ("rId3", parts[0].GetAttribute(RelNs + "id").GetValue());
        EXPECT_EQ("rId4", parts[1].GetAttribute(RelNs + "id").GetValue());
    }

    // 3. Verify [Content_Types].xml has Default Extension="vml" and Overrides for tables & comments.
    {
        const auto ctRoot = LoadXmlRoot(path, "[Content_Types].xml");

        std::map<std::string, std::string> defaults;
        for (const auto& def : ctRoot.GetElements(ContentTypeNs + "Default")) {
            defaults[def.GetAttribute("Extension").GetValue()] = def.GetAttribute("ContentType").GetValue();
        }
        ASSERT_NE(defaults.end(), defaults.find("vml"));
        EXPECT_EQ("application/vnd.openxmlformats-officedocument.vmlDrawing", defaults["vml"]);

        std::map<std::string, std::string> overrides;
        for (const auto& ov : ctRoot.GetElements(ContentTypeNs + "Override")) {
            overrides[ov.GetAttribute("PartName").GetValue()] = ov.GetAttribute("ContentType").GetValue();
        }
        EXPECT_EQ("application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml", overrides["/xl/tables/table1.xml"]);
        EXPECT_EQ("application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml", overrides["/xl/tables/table2.xml"]);
        EXPECT_EQ("application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml", overrides["/xl/comments1.xml"]);
    }

    // 4. Reload combined workbook and verify all features survive.
    {
        Workbook reloaded(path.string());
        auto& rSheet = reloaded.GetWorksheets()[0];
        EXPECT_EQ(3, rSheet.GetHyperlinks().GetCount());
        EXPECT_EQ(2, rSheet.GetListObjects().GetCount());
        EXPECT_EQ(2, rSheet.GetComments().GetCount());
        ASSERT_TRUE(rSheet.GetComments()["A5"].has_value());
        EXPECT_EQ("Note 1", rSheet.GetComments()["A5"]->GetNote());
        ASSERT_TRUE(rSheet.GetComments()["B6"].has_value());
        EXPECT_EQ("Note 2", rSheet.GetComments()["B6"]->GetNote());
    }
}

TEST(V267TablesAndCommentsTests, TablesAndCommentsRecoverableLoadDiagnostics)
{
    TempDir temp("v267-table-comment-diagnostics");

    // 1. Table diagnostics: TBL-L002 (unresolved rId), TBL-R001 (missing part),
    //    TBL-L001 (invalid ref), TBL-R004 (missing <tableColumns>).
    {
        const auto path = temp.Path("table-diagnostics.xlsx");

        const std::string sheetXml =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
            "<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>"
            "<tableParts count=\"4\">"
            "<tablePart r:id=\"rId99\"/>"
            "<tablePart r:id=\"rId1\"/>"
            "<tablePart r:id=\"rId2\"/>"
            "<tablePart r:id=\"rId3\"/>"
            "</tableParts>"
            "</worksheet>";

        const std::string sheetRels =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\" Target=\"../tables/missing.xml\"/>"
            "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\" Target=\"../tables/badRef.xml\"/>"
            "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\" Target=\"../tables/noCols.xml\"/>"
            "</Relationships>";

        const std::string badRefTable =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" id=\"2\" name=\"Bad\" displayName=\"Bad\" ref=\"NOT_A_RANGE\"/>";

        const std::string noColsTable =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" id=\"3\" name=\"SynthCols\" displayName=\"SynthCols\" ref=\"A1:C3\"/>";

        Package::CreatePackage(
            path,
            BuildSingleSheetPackage(
                sheetXml,
                {
                    {"xl/worksheets/_rels/sheet1.xml.rels", sheetRels},
                    {"xl/tables/badRef.xml", badRefTable},
                    {"xl/tables/noCols.xml", noColsTable},
                }));

        Workbook wb(path.string());
        const auto& diag = wb.GetLoadDiagnostics();
        EXPECT_TRUE(HasDiagnosticCode(diag, "TBL-L002"));
        EXPECT_TRUE(HasDiagnosticCode(diag, "TBL-R001"));
        EXPECT_TRUE(HasDiagnosticCode(diag, "TBL-L001"));
        EXPECT_TRUE(HasDiagnosticCode(diag, "TBL-R004"));

        // The 3 broken tables were skipped/dropped; SynthCols loaded with 3 synthesized columns.
        ASSERT_EQ(1, wb.GetWorksheets()[0].GetListObjects().GetCount());
        const auto synth = wb.GetWorksheets()[0].GetListObjects()[0];
        EXPECT_EQ("SynthCols", synth.GetDisplayName());
        ASSERT_EQ(3, synth.GetListColumns().GetCount());
        EXPECT_EQ("Column1", synth.GetListColumns()[0].GetName());
        EXPECT_EQ("Column2", synth.GetListColumns()[1].GetName());
        EXPECT_EQ("Column3", synth.GetListColumns()[2].GetName());
    }

    // 2. Comment diagnostics: COM-R001 (invalid ref) + COM-R002 (missing VML drawing).
    {
        const auto path = temp.Path("comment-r001-r002.xlsx");

        const std::string sheetXml =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
            "<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>"
            "</worksheet>";

        const std::string sheetRels =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments1.xml\"/>"
            "</Relationships>";

        const std::string commentsXml =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
            "<authors><author>Tester</author></authors>"
            "<commentList>"
            "<comment ref=\"INVALID_CELL\" authorId=\"0\"><text><r><t>Bad ref</t></r></text></comment>"
            "<comment ref=\"A1\" authorId=\"0\"><text><r><t>Valid note</t></r></text></comment>"
            "</commentList>"
            "</comments>";

        Package::CreatePackage(
            path,
            BuildSingleSheetPackage(
                sheetXml,
                {
                    {"xl/worksheets/_rels/sheet1.xml.rels", sheetRels},
                    {"xl/comments1.xml", commentsXml},
                }));

        Workbook wb(path.string());
        const auto& diag = wb.GetLoadDiagnostics();
        EXPECT_TRUE(HasDiagnosticCode(diag, "COM-R001"));
        EXPECT_TRUE(HasDiagnosticCode(diag, "COM-R002"));

        ASSERT_EQ(1, wb.GetWorksheets()[0].GetComments().GetCount());
        ASSERT_TRUE(wb.GetWorksheets()[0].GetComments()["A1"].has_value());
        EXPECT_EQ("Valid note", wb.GetWorksheets()[0].GetComments()["A1"]->GetNote());
    }

    // 3. Comment diagnostic: COM-R002 (missing comments part target).
    {
        const auto path = temp.Path("comment-missing-part.xlsx");

        const std::string sheetXml =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
            "<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>"
            "</worksheet>";

        const std::string sheetRels =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments_missing.xml\"/>"
            "</Relationships>";

        Package::CreatePackage(
            path,
            BuildSingleSheetPackage(
                sheetXml,
                {{"xl/worksheets/_rels/sheet1.xml.rels", sheetRels}}));

        Workbook wb(path.string());
        EXPECT_TRUE(HasDiagnosticCode(wb.GetLoadDiagnostics(), "COM-R002"));
        EXPECT_EQ(0, wb.GetWorksheets()[0].GetComments().GetCount());
    }

    // 4. Comment diagnostic: COM-R003 (VML drawing relationship without comments relationship).
    {
        const auto path = temp.Path("comment-vml-without-comments.xlsx");

        const std::string sheetXml =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
            "<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>"
            "<legacyDrawing r:id=\"rId1\"/>"
            "</worksheet>";

        const std::string sheetRels =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/vmlDrawing1.vml\"/>"
            "</Relationships>";

        Package::CreatePackage(
            path,
            BuildSingleSheetPackage(
                sheetXml,
                {
                    {"xl/worksheets/_rels/sheet1.xml.rels", sheetRels},
                    {"xl/drawings/vmlDrawing1.vml", "<xml/>"},
                }));

        Workbook wb(path.string());
        EXPECT_TRUE(HasDiagnosticCode(wb.GetLoadDiagnostics(), "COM-R003"));
        EXPECT_EQ(0, wb.GetWorksheets()[0].GetComments().GetCount());
    }
}
