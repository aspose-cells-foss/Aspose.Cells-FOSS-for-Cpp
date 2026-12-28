#include <gtest/gtest.h>

#include "Support/PackageTestSupport.h"
#include "Support/TestSupport.h"

#include "aspose/cells_foss/Border.h"
#include "aspose/cells_foss/Borders.h"
#include "aspose/cells_foss/BorderStyleType.h"
#include "aspose/cells_foss/Cell.h"
#include "aspose/cells_foss/CellArea.h"
#include "aspose/cells_foss/Cells.h"
#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/CellValueType.h"
#include "aspose/cells_foss/Color.h"
#include "aspose/cells_foss/ConditionalFormattingCollection.h"
#include "aspose/cells_foss/DateTime.h"
#include "aspose/cells_foss/DefinedNameCollection.h"
#include "aspose/cells_foss/FillPattern.h"
#include "aspose/cells_foss/Font.h"
#include "aspose/cells_foss/FontUnderlineType.h"
#include "aspose/cells_foss/FormatCondition.h"
#include "aspose/cells_foss/FormatConditionCollection.h"
#include "aspose/cells_foss/FormatConditionType.h"
#include "aspose/cells_foss/HorizontalAlignmentType.h"
#include "aspose/cells_foss/Hyperlink.h"
#include "aspose/cells_foss/HyperlinkCollection.h"
#include "aspose/cells_foss/LoadOptions.h"
#include "aspose/cells_foss/OperatorType.h"
#include "aspose/cells_foss/PageSetup.h"
#include "aspose/cells_foss/SaveOptions.h"
#include "aspose/cells_foss/Style.h"
#include "aspose/cells_foss/StyleFlag.h"
#include "aspose/cells_foss/Validation.h"
#include "aspose/cells_foss/ValidationCollection.h"
#include "aspose/cells_foss/ValidationType.h"
#include "aspose/cells_foss/VerticalAlignmentType.h"
#include "aspose/cells_foss/Workbook.h"
#include "aspose/cells_foss/Worksheet.h"
#include "aspose/cells_foss/WorksheetCollection.h"
#include "aspose/cells_foss/WorksheetProtection.h"
#include "aspose/cells_foss/XmlDocument.h"
#include "aspose/cells_foss/XmlElement.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <map>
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

XmlElement FindCellElement(const XmlElement& worksheetRoot, std::string_view cellRef)
{
    const auto sheetData = worksheetRoot.GetElement(MainNs + "sheetData");
    if (sheetData.IsNull()) {
        return {};
    }
    for (const auto& row : sheetData.GetElements(MainNs + "row")) {
        for (const auto& cell : row.GetElements(MainNs + "c")) {
            const auto rAttr = cell.GetAttribute("r");
            if (!rAttr.IsNull() && rAttr.GetValue() == cellRef) {
                return cell;
            }
        }
    }
    return {};
}

std::ptrdiff_t FindElementOrderIndex(const std::vector<std::string>& names, std::string_view target)
{
    const auto it = std::find(names.begin(), names.end(), target);
    return it == names.end() ? -1 : std::distance(names.begin(), it);
}

std::map<std::string, std::string> BuildSingleSheetPackage(
    const std::string& sheetXml,
    const std::string& stylesXml = {},
    const std::string& sharedStringsXml = {})
{
    std::string contentTypes =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
        "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
        "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
        "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>";

    std::string workbookRels =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>";

    int nextRelId = 2;
    std::map<std::string, std::string> entries;
    if (!stylesXml.empty()) {
        contentTypes += "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>";
        workbookRels += "<Relationship Id=\"rId" + std::to_string(nextRelId++) + "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>";
        entries["xl/styles.xml"] = stylesXml;
    }
    if (!sharedStringsXml.empty()) {
        contentTypes += "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>";
        workbookRels += "<Relationship Id=\"rId" + std::to_string(nextRelId++) + "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>";
        entries["xl/sharedStrings.xml"] = sharedStringsXml;
    }

    contentTypes += "</Types>";
    workbookRels += "</Relationships>";

    entries["[Content_Types].xml"] = contentTypes;
    entries["_rels/.rels"] = kMinimalRootRels;
    entries["xl/workbook.xml"] =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
        "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>"
        "</workbook>";
    entries["xl/_rels/workbook.xml.rels"] = workbookRels;
    entries["xl/worksheets/sheet1.xml"] = sheetXml;
    return entries;
}

}  // namespace

TEST(V267CoreAndStyleTests, CellValueTypeBitmaskAndLegacyAliases)
{
    EXPECT_EQ(0, static_cast<int>(CellValueType::IsUnknown));
    EXPECT_EQ(1, static_cast<int>(CellValueType::IsNull));
    EXPECT_EQ(2, static_cast<int>(CellValueType::IsNumeric));
    EXPECT_EQ(4, static_cast<int>(CellValueType::IsDateTime));
    EXPECT_EQ(8, static_cast<int>(CellValueType::IsString));
    EXPECT_EQ(16, static_cast<int>(CellValueType::IsBool));
    EXPECT_EQ(32, static_cast<int>(CellValueType::IsError));

    EXPECT_EQ(CellValueType::IsUnknown, CellValueType::Formula);
    EXPECT_EQ(CellValueType::IsNull, CellValueType::Blank);
    EXPECT_EQ(CellValueType::IsNumeric, CellValueType::Number);
    EXPECT_EQ(CellValueType::IsDateTime, CellValueType::DateTime);
    EXPECT_EQ(CellValueType::IsString, CellValueType::String);
    EXPECT_EQ(CellValueType::IsBool, CellValueType::Boolean);
}

TEST(V267CoreAndStyleTests, FontUnderlineTypeValuesAndFontCompatApis)
{
    EXPECT_EQ(0, static_cast<int>(FontUnderlineType::None));
    EXPECT_EQ(1, static_cast<int>(FontUnderlineType::Single));
    EXPECT_EQ(2, static_cast<int>(FontUnderlineType::Double));
    EXPECT_EQ(3, static_cast<int>(FontUnderlineType::Accounting));
    EXPECT_EQ(4, static_cast<int>(FontUnderlineType::DoubleAccounting));
    EXPECT_EQ(5, static_cast<int>(FontUnderlineType::Dash));
    EXPECT_EQ(6, static_cast<int>(FontUnderlineType::DashDotDotHeavy));
    EXPECT_EQ(7, static_cast<int>(FontUnderlineType::DashDotHeavy));
    EXPECT_EQ(8, static_cast<int>(FontUnderlineType::DashedHeavy));
    EXPECT_EQ(9, static_cast<int>(FontUnderlineType::DashLong));
    EXPECT_EQ(10, static_cast<int>(FontUnderlineType::DashLongHeavy));
    EXPECT_EQ(11, static_cast<int>(FontUnderlineType::DotDash));
    EXPECT_EQ(12, static_cast<int>(FontUnderlineType::DotDotDash));
    EXPECT_EQ(13, static_cast<int>(FontUnderlineType::Dotted));
    EXPECT_EQ(14, static_cast<int>(FontUnderlineType::DottedHeavy));
    EXPECT_EQ(15, static_cast<int>(FontUnderlineType::Heavy));
    EXPECT_EQ(16, static_cast<int>(FontUnderlineType::Wave));
    EXPECT_EQ(17, static_cast<int>(FontUnderlineType::WavyDouble));
    EXPECT_EQ(18, static_cast<int>(FontUnderlineType::WavyHeavy));
    EXPECT_EQ(19, static_cast<int>(FontUnderlineType::Words));

    Font font;
    EXPECT_EQ(FontUnderlineType::None, font.GetUnderlineType());
    EXPECT_FALSE(font.GetUnderline());

    // Legacy SetUnderline(true) upgrades None -> Single, never downgrades Double.
    font.SetUnderline(true);
    EXPECT_EQ(FontUnderlineType::Single, font.GetUnderlineType());
    EXPECT_TRUE(font.GetUnderline());

    font.SetUnderlineType(FontUnderlineType::Double);
    EXPECT_TRUE(font.GetUnderline());
    font.SetUnderline(true);
    EXPECT_EQ(FontUnderlineType::Double, font.GetUnderlineType());

    font.SetUnderline(false);
    EXPECT_EQ(FontUnderlineType::None, font.GetUnderlineType());
    EXPECT_FALSE(font.GetUnderline());

    // DoubleSize / IsBold / IsItalic / IsStrikeout stay synced with legacy getters/setters.
    font.SetDoubleSize(14.5);
    EXPECT_DOUBLE_EQ(14.5, font.GetDoubleSize());
    EXPECT_DOUBLE_EQ(14.5, font.GetSize());
    font.SetSize(12.25);
    EXPECT_DOUBLE_EQ(12.25, font.GetDoubleSize());

    font.SetIsBold(true);
    EXPECT_TRUE(font.GetIsBold());
    EXPECT_TRUE(font.GetBold());
    font.SetBold(false);
    EXPECT_FALSE(font.GetIsBold());

    font.SetIsItalic(true);
    EXPECT_TRUE(font.GetIsItalic());
    EXPECT_TRUE(font.GetItalic());
    font.SetItalic(false);
    EXPECT_FALSE(font.GetIsItalic());

    font.SetIsStrikeout(true);
    EXPECT_TRUE(font.GetIsStrikeout());
    EXPECT_TRUE(font.GetStrikeThrough());
    font.SetStrikeThrough(false);
    EXPECT_FALSE(font.GetIsStrikeout());

    // Signed negative ARGB int (high bit set) must round-trip without UB.
    const int opaqueArgb = static_cast<int>(0xFF112233u);
    font.SetArgbColor(opaqueArgb);
    EXPECT_EQ(opaqueArgb, font.GetArgbColor());
    EXPECT_EQ(Color::FromArgb(0xFF, 0x11, 0x22, 0x33), font.GetColor());

    const int translucentArgb = 0x7F445566;
    font.SetArgbColor(translucentArgb);
    EXPECT_EQ(translucentArgb, font.GetArgbColor());
    EXPECT_EQ(Color::FromArgb(0x7F, 0x44, 0x55, 0x66), font.GetColor());

    font.SetArgbColor(0);
    EXPECT_EQ(0, font.GetArgbColor());
    EXPECT_EQ(Color::Empty(), font.GetColor());

    // Equality, hashing, and ToString.
    Font a;
    a.SetName("Arial");
    a.SetDoubleSize(13.0);
    a.SetIsBold(true);
    a.SetUnderlineType(FontUnderlineType::Accounting);
    a.SetArgbColor(opaqueArgb);

    Font b = a.Clone();
    EXPECT_TRUE(a.Equals(b));
    EXPECT_TRUE(a == b);
    EXPECT_FALSE(a != b);
    EXPECT_EQ(a.GetHashCode(), b.GetHashCode());

    b.SetUnderlineType(FontUnderlineType::DoubleAccounting);
    EXPECT_FALSE(a.Equals(b));
    EXPECT_FALSE(a == b);
    EXPECT_TRUE(a != b);

    const std::string description = a.ToString();
    EXPECT_FALSE(description.empty());
    EXPECT_TRUE(Contains(description, "Arial"));
}

TEST(V267CoreAndStyleTests, StyleAndBordersMutableAccessCopyQuotePrefixAndEquality)
{
    Style style;
    EXPECT_FALSE(style.GetQuotePrefix());

    // In-place mutable access to Font, Borders, and individual Border sides.
    style.GetFont().SetName("Georgia");
    style.GetFont().SetIsBold(true);
    style.GetFont().SetUnderlineType(FontUnderlineType::Double);

    style.GetBorders().GetLeft().SetLineStyle(BorderStyleType::Thin);
    style.GetBorders().GetLeft().SetColor(Color::FromArgb(255, 10, 20, 30));
    style.GetBorders().GetRight().SetLineStyle(BorderStyleType::Dashed);
    style.GetBorders().GetTop().SetLineStyle(BorderStyleType::Medium);
    style.GetBorders().GetBottom().SetLineStyle(BorderStyleType::Double);
    style.GetBorders().GetDiagonal().SetLineStyle(BorderStyleType::Hair);
    style.GetBorders().SetDiagonalUp(true);

    style.SetPattern(FillPattern::Solid);
    style.SetForegroundColor(Color::FromArgb(255, 255, 242, 204));
    style.SetQuotePrefix(true);

    EXPECT_EQ("Georgia", style.GetFont().GetName());
    EXPECT_TRUE(style.GetFont().GetIsBold());
    EXPECT_EQ(FontUnderlineType::Double, style.GetFont().GetUnderlineType());
    EXPECT_EQ(BorderStyleType::Thin, style.GetBorders().GetLeft().GetLineStyle());
    EXPECT_EQ(Color::FromArgb(255, 10, 20, 30), style.GetBorders().GetLeft().GetColor());
    EXPECT_EQ(BorderStyleType::Dashed, style.GetBorders().GetRight().GetLineStyle());
    EXPECT_EQ(BorderStyleType::Medium, style.GetBorders().GetTop().GetLineStyle());
    EXPECT_EQ(BorderStyleType::Double, style.GetBorders().GetBottom().GetLineStyle());
    EXPECT_EQ(BorderStyleType::Hair, style.GetBorders().GetDiagonal().GetLineStyle());
    EXPECT_TRUE(style.GetQuotePrefix());

    Style copied;
    copied.Copy(style);
    EXPECT_TRUE(style.Equals(copied));
    EXPECT_TRUE(style == copied);
    EXPECT_FALSE(style != copied);
    EXPECT_EQ(style.GetHashCode(), copied.GetHashCode());

    // Copy must be independent of subsequent source mutations.
    style.GetFont().SetName("Courier New");
    style.GetBorders().GetLeft().SetLineStyle(BorderStyleType::Thick);
    style.SetQuotePrefix(false);
    EXPECT_EQ("Georgia", copied.GetFont().GetName());
    EXPECT_EQ(BorderStyleType::Thin, copied.GetBorders().GetLeft().GetLineStyle());
    EXPECT_TRUE(copied.GetQuotePrefix());
    EXPECT_FALSE(style.Equals(copied));
    EXPECT_TRUE(style != copied);

    // Differing ONLY in QuotePrefix must make two styles unequal.
    Style quoteA;
    Style quoteB;
    quoteB.SetQuotePrefix(true);
    EXPECT_FALSE(quoteA.Equals(quoteB));
    EXPECT_TRUE(quoteA != quoteB);
}

TEST(V267CoreAndStyleTests, StyleFlagDefaultsAndSelectiveCellApplication)
{
    StyleFlag flag;
    EXPECT_FALSE(flag.GetAlignments());
    EXPECT_FALSE(flag.GetAll());
    EXPECT_FALSE(flag.GetBorders());
    EXPECT_FALSE(flag.GetBottomBorder());
    EXPECT_FALSE(flag.GetCellShading());
    EXPECT_FALSE(flag.GetDiagonalDownBorder());
    EXPECT_FALSE(flag.GetDiagonalUpBorder());
    EXPECT_FALSE(flag.GetFont());
    EXPECT_FALSE(flag.GetFontBold());
    EXPECT_FALSE(flag.GetFontColor());
    EXPECT_FALSE(flag.GetFontItalic());
    EXPECT_FALSE(flag.GetFontName());
    EXPECT_FALSE(flag.GetFontSize());
    EXPECT_FALSE(flag.GetFontStrike());
    EXPECT_FALSE(flag.GetFontUnderline());
    EXPECT_FALSE(flag.GetHorizontalAlignment());
    EXPECT_FALSE(flag.GetHidden());
    EXPECT_FALSE(flag.GetIndent());
    EXPECT_FALSE(flag.GetLeftBorder());
    EXPECT_FALSE(flag.GetLocked());
    EXPECT_FALSE(flag.GetNumberFormat());
    EXPECT_FALSE(flag.GetQuotePrefix());
    EXPECT_FALSE(flag.GetRightBorder());
    EXPECT_FALSE(flag.GetRotation());
    EXPECT_FALSE(flag.GetShrinkToFit());
    EXPECT_FALSE(flag.GetTextDirection());
    EXPECT_FALSE(flag.GetTopBorder());
    EXPECT_FALSE(flag.GetVerticalAlignment());
    EXPECT_FALSE(flag.GetWrapText());

    // Toggle every flag setter/getter pair.
    flag.SetAlignments(true);
    flag.SetAll(true);
    flag.SetBorders(true);
    flag.SetBottomBorder(true);
    flag.SetCellShading(true);
    flag.SetDiagonalDownBorder(true);
    flag.SetDiagonalUpBorder(true);
    flag.SetFont(true);
    flag.SetFontBold(true);
    flag.SetFontColor(true);
    flag.SetFontItalic(true);
    flag.SetFontName(true);
    flag.SetFontSize(true);
    flag.SetFontStrike(true);
    flag.SetFontUnderline(true);
    flag.SetHorizontalAlignment(true);
    flag.SetHidden(true);
    flag.SetIndent(true);
    flag.SetLeftBorder(true);
    flag.SetLocked(true);
    flag.SetNumberFormat(true);
    flag.SetQuotePrefix(true);
    flag.SetRightBorder(true);
    flag.SetRotation(true);
    flag.SetShrinkToFit(true);
    flag.SetTextDirection(true);
    flag.SetTopBorder(true);
    flag.SetVerticalAlignment(true);
    flag.SetWrapText(true);

    EXPECT_TRUE(flag.GetAlignments());
    EXPECT_TRUE(flag.GetAll());
    EXPECT_TRUE(flag.GetBorders());
    EXPECT_TRUE(flag.GetBottomBorder());
    EXPECT_TRUE(flag.GetCellShading());
    EXPECT_TRUE(flag.GetDiagonalDownBorder());
    EXPECT_TRUE(flag.GetDiagonalUpBorder());
    EXPECT_TRUE(flag.GetFont());
    EXPECT_TRUE(flag.GetFontBold());
    EXPECT_TRUE(flag.GetFontColor());
    EXPECT_TRUE(flag.GetFontItalic());
    EXPECT_TRUE(flag.GetFontName());
    EXPECT_TRUE(flag.GetFontSize());
    EXPECT_TRUE(flag.GetFontStrike());
    EXPECT_TRUE(flag.GetFontUnderline());
    EXPECT_TRUE(flag.GetHorizontalAlignment());
    EXPECT_TRUE(flag.GetHidden());
    EXPECT_TRUE(flag.GetIndent());
    EXPECT_TRUE(flag.GetLeftBorder());
    EXPECT_TRUE(flag.GetLocked());
    EXPECT_TRUE(flag.GetNumberFormat());
    EXPECT_TRUE(flag.GetQuotePrefix());
    EXPECT_TRUE(flag.GetRightBorder());
    EXPECT_TRUE(flag.GetRotation());
    EXPECT_TRUE(flag.GetShrinkToFit());
    EXPECT_TRUE(flag.GetTextDirection());
    EXPECT_TRUE(flag.GetTopBorder());
    EXPECT_TRUE(flag.GetVerticalAlignment());
    EXPECT_TRUE(flag.GetWrapText());

    Workbook workbook;
    auto cell = workbook.GetWorksheets()[0].GetCells()["B2"];
    cell.PutValue(1234.5);

    Style initialStyle = cell.GetStyle(true);
    initialStyle.GetFont().SetName("Calibri");
    initialStyle.GetFont().SetIsItalic(true);
    initialStyle.GetFont().SetIsBold(false);
    initialStyle.SetPattern(FillPattern::Solid);
    initialStyle.SetForegroundColor(Color::FromArgb(255, 255, 255, 0));
    initialStyle.SetNumberFormat("#,##0.00");
    initialStyle.GetBorders().GetRight().SetLineStyle(BorderStyleType::Thin);
    initialStyle.GetBorders().GetRight().SetColor(Color::FromArgb(255, 0, 0, 255));
    initialStyle.SetHorizontalAlignment(HorizontalAlignmentType::Right);
    initialStyle.SetQuotePrefix(false);
    cell.SetStyle(initialStyle, true);

    Style patchStyle;
    patchStyle.GetFont().SetName("Arial");
    patchStyle.GetFont().SetIsBold(true);
    patchStyle.GetFont().SetIsItalic(false);
    patchStyle.SetPattern(FillPattern::Solid);
    patchStyle.SetForegroundColor(Color::FromArgb(255, 0, 128, 0));
    patchStyle.SetNumberFormat("0.0%");
    patchStyle.GetBorders().GetLeft().SetLineStyle(BorderStyleType::Double);
    patchStyle.GetBorders().GetLeft().SetColor(Color::FromArgb(255, 255, 0, 0));
    patchStyle.GetBorders().GetRight().SetLineStyle(BorderStyleType::Dashed);
    patchStyle.SetHorizontalAlignment(HorizontalAlignmentType::Center);
    patchStyle.SetQuotePrefix(true);

    StyleFlag selective;
    selective.SetFontBold(true);
    selective.SetLeftBorder(true);
    selective.SetQuotePrefix(true);
    cell.SetStyle(patchStyle, selective);

    const Style afterSelective = cell.GetStyle(false);
    EXPECT_TRUE(afterSelective.GetFont().GetIsBold());
    EXPECT_EQ(BorderStyleType::Double, afterSelective.GetBorders().GetLeft().GetLineStyle());
    EXPECT_EQ(Color::FromArgb(255, 255, 0, 0), afterSelective.GetBorders().GetLeft().GetColor());
    EXPECT_TRUE(afterSelective.GetQuotePrefix());

    // Unflagged properties must remain untouched.
    EXPECT_EQ("Calibri", afterSelective.GetFont().GetName());
    EXPECT_TRUE(afterSelective.GetFont().GetIsItalic());
    EXPECT_EQ(FillPattern::Solid, afterSelective.GetPattern());
    EXPECT_EQ(Color::FromArgb(255, 255, 255, 0), afterSelective.GetForegroundColor());
    EXPECT_EQ("#,##0.00", afterSelective.GetNumberFormat());
    EXPECT_EQ(BorderStyleType::Thin, afterSelective.GetBorders().GetRight().GetLineStyle());
    EXPECT_EQ(Color::FromArgb(255, 0, 0, 255), afterSelective.GetBorders().GetRight().GetColor());
    EXPECT_EQ(HorizontalAlignmentType::Right, afterSelective.GetHorizontalAlignment());

    // All=true replaces the entire style.
    StyleFlag replaceAll;
    replaceAll.SetAll(true);
    cell.SetStyle(patchStyle, replaceAll);

    const Style afterAll = cell.GetStyle();
    EXPECT_EQ(patchStyle, afterAll);
}

TEST(V267CoreAndStyleTests, CellAreaPropertiesComparisonOrderingAndToString)
{
    CellArea defaultArea;
    EXPECT_EQ(0, defaultArea.GetTotalRows());
    EXPECT_EQ(0, defaultArea.GetTotalColumns());

    CellArea area = CellArea::CreateCellArea(1, 2, 4, 5);
    EXPECT_EQ(1, area.GetStartRow());
    EXPECT_EQ(4, area.GetEndRow());
    EXPECT_EQ(2, area.GetStartColumn());
    EXPECT_EQ(5, area.GetEndColumn());
    EXPECT_EQ(1, area.GetFirstRow());
    EXPECT_EQ(2, area.GetFirstColumn());
    EXPECT_EQ(4, area.GetTotalRows());
    EXPECT_EQ(4, area.GetTotalColumns());
    EXPECT_EQ("R1C2:R4C5", area.ToString());

    area.SetStartRow(2);
    area.SetEndRow(6);
    area.SetStartColumn(3);
    area.SetEndColumn(7);
    EXPECT_EQ(2, area.GetStartRow());
    EXPECT_EQ(6, area.GetEndRow());
    EXPECT_EQ(3, area.GetStartColumn());
    EXPECT_EQ(7, area.GetEndColumn());
    EXPECT_EQ(5, area.GetTotalRows());
    EXPECT_EQ(5, area.GetTotalColumns());
    EXPECT_EQ("R2C3:R6C7", area.ToString());

    const CellArea a = CellArea::CreateCellArea(1, 1, 3, 3);
    const CellArea b = CellArea::CreateCellArea(1, 1, 3, 3);
    const CellArea c = CellArea::CreateCellArea(1, 2, 2, 2);
    const CellArea d = CellArea::CreateCellArea(1, 1, 4, 3);
    const CellArea e = CellArea::CreateCellArea(2, 0, 2, 0);

    EXPECT_EQ(0, a.CompareTo(b));
    EXPECT_TRUE(a == b);
    EXPECT_FALSE(a != b);
    EXPECT_FALSE(a < b);

    EXPECT_LT(a.CompareTo(d), 0);
    EXPECT_GT(d.CompareTo(a), 0);
    EXPECT_TRUE(a < d);
    EXPECT_TRUE(d < c);
    EXPECT_TRUE(c < e);
    EXPECT_TRUE(a != c);
}

TEST(V267CoreAndStyleTests, CellPutValueIntegerOverloadsAndStringConversion)
{
    Workbook workbook;
    auto& cells = workbook.GetWorksheets()[0].GetCells();

    // Integer overloads compile unambiguously.
    const std::int64_t bigSigned = 9876543210LL;
    const std::uint32_t bigUnsigned = 4000000000u;
    const std::size_t sizeVal = 42u;

    cells["A1"].PutValue(bigSigned);
    cells["A2"].PutValue(bigUnsigned);
    cells["A3"].PutValue(sizeVal);

    EXPECT_EQ(CellValueType::IsNumeric, cells["A1"].GetType());
    EXPECT_DOUBLE_EQ(9876543210.0, cells["A1"].GetValue().AsDouble());
    EXPECT_EQ(CellValueType::IsNumeric, cells["A2"].GetType());
    EXPECT_DOUBLE_EQ(4000000000.0, cells["A2"].GetValue().AsDouble());
    EXPECT_EQ(CellValueType::IsNumeric, cells["A3"].GetType());
    EXPECT_DOUBLE_EQ(42.0, cells["A3"].GetValue().AsDouble());

    // String conversion with isConverted == true (const char*, string_view, std::string).
    cells["B1"].PutValue("42", true);
    cells["B2"].PutValue(std::string_view("1,234.5"), true);
    cells["B3"].PutValue(std::string("true"), true, false);
    cells["B4"].PutValue("FALSE", true, true);
    cells["B5"].PutValue("2025-03-15", true);
    cells["B6"].PutValue("hello", true);
    cells["B7"].PutValue("NaN", true);
    cells["B8"].PutValue("Infinity", true);

    EXPECT_EQ(CellValueType::IsNumeric, cells["B1"].GetType());
    EXPECT_DOUBLE_EQ(42.0, cells["B1"].GetValue().AsDouble());

    EXPECT_EQ(CellValueType::IsNumeric, cells["B2"].GetType());
    EXPECT_DOUBLE_EQ(1234.5, cells["B2"].GetValue().AsDouble());

    EXPECT_EQ(CellValueType::IsBool, cells["B3"].GetType());
    EXPECT_TRUE(cells["B3"].GetValue().AsBool());

    EXPECT_EQ(CellValueType::IsBool, cells["B4"].GetType());
    EXPECT_FALSE(cells["B4"].GetValue().AsBool());

    EXPECT_EQ(CellValueType::IsDateTime, cells["B5"].GetType());
    EXPECT_EQ(DateTime(2025, 3, 15), cells["B5"].GetValue().AsDateTime());

    EXPECT_EQ(CellValueType::IsString, cells["B6"].GetType());
    EXPECT_EQ("hello", cells["B6"].GetStringValue());

    EXPECT_EQ(CellValueType::IsString, cells["B7"].GetType());
    EXPECT_EQ("NaN", cells["B7"].GetStringValue());

    EXPECT_EQ(CellValueType::IsString, cells["B8"].GetType());
    EXPECT_EQ("Infinity", cells["B8"].GetStringValue());

    // When isConverted == false, numeric/boolean text stays IsString.
    cells["C1"].PutValue("42", false);
    cells["C2"].PutValue(std::string_view("true"), false, true);
    EXPECT_EQ(CellValueType::IsString, cells["C1"].GetType());
    EXPECT_EQ("42", cells["C1"].GetStringValue());
    EXPECT_EQ(CellValueType::IsString, cells["C2"].GetType());
    EXPECT_EQ("true", cells["C2"].GetStringValue());
}

TEST(V267CoreAndStyleTests, CellsDefaultStyleModifiesWorkbookDefaultAndRoundTrips)
{
    TempDir temp("v267-default-style");
    const auto path = temp.Path("default-style.xlsx");

    Workbook workbook;
    auto& sheet1 = workbook.GetWorksheets()[0];
    workbook.GetWorksheets().Add("Second");

    Style defaultStyle = sheet1.GetCells().GetStyle();
    defaultStyle.GetFont().SetName("Verdana");
    defaultStyle.GetFont().SetDoubleSize(13.0);
    sheet1.GetCells().SetStyle(defaultStyle);

    // Untouched cells across sheets inherit the updated workbook default style.
    EXPECT_EQ("Verdana", sheet1.GetCells().GetStyle().GetFont().GetName());
    EXPECT_DOUBLE_EQ(13.0, sheet1.GetCells().GetStyle().GetFont().GetDoubleSize());
    EXPECT_EQ("Verdana", sheet1.GetCells()["D4"].GetStyle().GetFont().GetName());
    EXPECT_EQ("Verdana", workbook.GetWorksheets()[1].GetCells()["A1"].GetStyle().GetFont().GetName());

    sheet1.GetCells()["A1"].PutValue("DefaultStyled");
    workbook.Save(path.string());

    Workbook loaded(path.string());
    EXPECT_EQ("Verdana", loaded.GetWorksheets()[0].GetCells().GetStyle().GetFont().GetName());
    EXPECT_DOUBLE_EQ(13.0, loaded.GetWorksheets()[0].GetCells().GetStyle().GetFont().GetDoubleSize());
    EXPECT_EQ("Verdana", loaded.GetWorksheets()[0].GetCells()["A1"].GetStyle().GetFont().GetName());
}

TEST(V267CoreAndStyleTests, HyperlinkFallbackDisplayTextAndCollectionManagement)
{
    Workbook workbook;
    auto& sheet = workbook.GetWorksheets()[0];
    auto& otherSheet = workbook.GetWorksheets()[workbook.GetWorksheets().Add("Other")];

    const int idx0 = sheet.GetHyperlinks().Add("A1", 1, 1, "https://example.com/first");
    const int idx1 = sheet.GetHyperlinks().Add("B2", 1, 1, "https://example.com/second");

    // Empty TextToDisplay falls back to Address.
    auto link0 = sheet.GetHyperlinks()[idx0];
    EXPECT_EQ("https://example.com/first", link0.GetTextToDisplay());
    link0.SetTextToDisplay("First Link");
    EXPECT_EQ("First Link", link0.GetTextToDisplay());
    link0.SetTextToDisplay("");
    EXPECT_EQ("https://example.com/first", link0.GetTextToDisplay());

    // Capacity validation and growth.
    sheet.GetHyperlinks().SetCapacity(16);
    EXPECT_GE(sheet.GetHyperlinks().GetCapacity(), 16);
    EXPECT_THROW(sheet.GetHyperlinks().SetCapacity(1), CellsException);

    // Foreign-worksheet hyperlink and overlapping replacement must throw.
    otherSheet.GetHyperlinks().Add("C3", 1, 1, "https://example.com/other");
    EXPECT_THROW(sheet.GetHyperlinks().Set(idx0, otherSheet.GetHyperlinks()[0]), CellsException);
    EXPECT_THROW(sheet.GetHyperlinks().Set(idx0, sheet.GetHyperlinks()[idx1]), CellsException);
    EXPECT_THROW(sheet.GetHyperlinks().Set(-1, link0), CellsException);
    EXPECT_THROW(sheet.GetHyperlinks().Set(5, link0), CellsException);

    // Deleting link1 keeps its owner reference so Set(0, detached) replaces slot 0 with a clone.
    auto detached = sheet.GetHyperlinks()[idx1];
    detached.SetTextToDisplay("Replacement");
    detached.Delete();
    ASSERT_EQ(1, sheet.GetHyperlinks().GetCount());

    sheet.GetHyperlinks().Set(idx0, detached);
    EXPECT_EQ("B2", sheet.GetHyperlinks()[0].GetArea());
    EXPECT_EQ("https://example.com/second", sheet.GetHyperlinks()[0].GetAddress());
    EXPECT_EQ("Replacement", sheet.GetHyperlinks()[0].GetTextToDisplay());

    // Mutating detached handle afterwards does not mutate the cloned entry in slot 0.
    detached.SetTextToDisplay("MutatedAfterSet");
    EXPECT_EQ("Replacement", sheet.GetHyperlinks()[0].GetTextToDisplay());

    sheet.GetHyperlinks().Clear();
    EXPECT_EQ(0, sheet.GetHyperlinks().GetCount());
}

TEST(V267CoreAndStyleTests, ErrorValuesAndFormulaErrorCachesRoundTrip)
{
    TempDir temp("v267-errors");
    const auto inputPath = temp.Path("errors-in.xlsx");
    const auto outputPath = temp.Path("errors-out.xlsx");

    const std::string sheetXml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
        "<sheetData>"
        "<row r=\"1\">"
        "<c r=\"A1\" t=\"e\"><v>#N/A</v></c>"
        "</row>"
        "<row r=\"2\">"
        "<c r=\"A2\" t=\"e\"><f>1/0</f><v>#DIV/0!</v></c>"
        "</row>"
        "<row r=\"3\">"
        "<c r=\"A3\" t=\"str\"><f>\"#REF!\"</f><v>#REF!</v></c>"
        "</row>"
        "</sheetData>"
        "</worksheet>";

    Package::CreatePackage(inputPath, BuildSingleSheetPackage(sheetXml));

    Workbook workbook(inputPath.string());
    auto& cells = workbook.GetWorksheets()[0].GetCells();

    EXPECT_EQ(CellValueType::IsError, cells["A1"].GetType());
    EXPECT_EQ("#N/A", cells["A1"].GetStringValue());
    EXPECT_EQ("", cells["A1"].GetFormula());

    // Formula cells report IsUnknown in .NET 26.7.0 while preserving the cached error value.
    EXPECT_EQ(CellValueType::IsUnknown, cells["A2"].GetType());
    EXPECT_EQ("=1/0", cells["A2"].GetFormula());
    EXPECT_EQ("#DIV/0!", cells["A2"].GetStringValue());

    EXPECT_EQ(CellValueType::IsUnknown, cells["A3"].GetType());
    EXPECT_EQ("=\"#REF!\"", cells["A3"].GetFormula());
    EXPECT_EQ("#REF!", cells["A3"].GetStringValue());

    // Plain string "#N/A" must stay IsString and never be coerced to an error cell.
    cells["B1"].PutValue("#N/A");
    EXPECT_EQ(CellValueType::IsString, cells["B1"].GetType());
    EXPECT_EQ("#N/A", cells["B1"].GetStringValue());

    workbook.Save(outputPath.string());

    const auto root = LoadXmlRoot(outputPath, "xl/worksheets/sheet1.xml");
    const auto cellA1 = FindCellElement(root, "A1");
    ASSERT_FALSE(cellA1.IsNull());
    ASSERT_FALSE(cellA1.GetAttribute("t").IsNull());
    EXPECT_EQ("e", cellA1.GetAttribute("t").GetValue());
    EXPECT_TRUE(cellA1.GetElement(MainNs + "f").IsNull());
    ASSERT_FALSE(cellA1.GetElement(MainNs + "v").IsNull());
    EXPECT_EQ("#N/A", cellA1.GetElement(MainNs + "v").GetValue());

    const auto cellA2 = FindCellElement(root, "A2");
    ASSERT_FALSE(cellA2.IsNull());
    ASSERT_FALSE(cellA2.GetAttribute("t").IsNull());
    EXPECT_EQ("e", cellA2.GetAttribute("t").GetValue());
    ASSERT_FALSE(cellA2.GetElement(MainNs + "f").IsNull());
    EXPECT_EQ("1/0", cellA2.GetElement(MainNs + "f").GetValue());
    ASSERT_FALSE(cellA2.GetElement(MainNs + "v").IsNull());
    EXPECT_EQ("#DIV/0!", cellA2.GetElement(MainNs + "v").GetValue());

    const auto cellA3 = FindCellElement(root, "A3");
    ASSERT_FALSE(cellA3.IsNull());
    ASSERT_FALSE(cellA3.GetAttribute("t").IsNull());
    EXPECT_EQ("str", cellA3.GetAttribute("t").GetValue());
    ASSERT_FALSE(cellA3.GetElement(MainNs + "v").IsNull());
    EXPECT_EQ("#REF!", cellA3.GetElement(MainNs + "v").GetValue());

    const auto cellB1 = FindCellElement(root, "B1");
    ASSERT_FALSE(cellB1.IsNull());
    ASSERT_FALSE(cellB1.GetAttribute("t").IsNull());
    EXPECT_NE("e", cellB1.GetAttribute("t").GetValue());

    Workbook reloaded(outputPath.string());
    auto& reloadedCells = reloaded.GetWorksheets()[0].GetCells();
    EXPECT_EQ(CellValueType::IsError, reloadedCells["A1"].GetType());
    EXPECT_EQ("#N/A", reloadedCells["A1"].GetStringValue());
    EXPECT_EQ(CellValueType::IsUnknown, reloadedCells["A2"].GetType());
    EXPECT_EQ("=1/0", reloadedCells["A2"].GetFormula());
    EXPECT_EQ("#DIV/0!", reloadedCells["A2"].GetStringValue());
    EXPECT_EQ(CellValueType::IsString, reloadedCells["B1"].GetType());
    EXPECT_EQ("#N/A", reloadedCells["B1"].GetStringValue());
}

TEST(V267CoreAndStyleTests, DifferentialFormatDxfFillColorReversalRoundTrip)
{
    TempDir temp("v267-dxf-reversal");
    const auto path1 = temp.Path("dxf-1.xlsx");
    const auto path2 = temp.Path("dxf-2.xlsx");

    const Color solidPink = Color::FromArgb(255, 255, 199, 206);
    const Color patternFg = Color::FromArgb(255, 0x11, 0x22, 0x33);
    const Color patternBg = Color::FromArgb(255, 0x44, 0x55, 0x66);

    Workbook workbook;
    auto& sheet = workbook.GetWorksheets()[0];
    sheet.GetCells()["A1"].PutValue(25);

    auto cf = sheet.GetConditionalFormattings()[sheet.GetConditionalFormattings().Add()];
    cf.AddArea(CellArea::CreateCellArea("A1", "A5"));

    auto solidRule = cf[cf.AddCondition(FormatConditionType::CellValue, OperatorType::GreaterThan, "10", "")];
    Style solidStyle = solidRule.GetStyle();
    solidStyle.SetPattern(FillPattern::Solid);
    solidStyle.SetForegroundColor(solidPink);
    solidRule.SetStyle(solidStyle);

    auto patternRule = cf[cf.AddCondition(FormatConditionType::CellValue, OperatorType::LessThan, "0", "")];
    Style patternStyle = patternRule.GetStyle();
    patternStyle.SetPattern(FillPattern::LightGrid);
    patternStyle.SetForegroundColor(patternFg);
    patternStyle.SetBackgroundColor(patternBg);
    patternRule.SetStyle(patternStyle);

    workbook.Save(path1.string());

    // Verify saved xl/styles.xml writes solid ForegroundColor to bgColor in <dxf>.
    {
        const auto stylesRoot = LoadXmlRoot(path1, "xl/styles.xml");
        const auto dxfs = stylesRoot.GetElement(MainNs + "dxfs");
        ASSERT_FALSE(dxfs.IsNull());
        const auto dxfList = dxfs.GetElements(MainNs + "dxf");
        ASSERT_EQ(2u, dxfList.size());

        const auto solidPatternFill = dxfList[0].GetElement(MainNs + "fill").GetElement(MainNs + "patternFill");
        ASSERT_FALSE(solidPatternFill.IsNull());
        EXPECT_EQ("solid", solidPatternFill.GetAttribute("patternType").GetValue());
        EXPECT_TRUE(solidPatternFill.GetElement(MainNs + "fgColor").IsNull());
        const auto solidBg = solidPatternFill.GetElement(MainNs + "bgColor");
        ASSERT_FALSE(solidBg.IsNull());
        EXPECT_EQ("FFFFC7CE", solidBg.GetAttribute("rgb").GetValue());

        const auto gridPatternFill = dxfList[1].GetElement(MainNs + "fill").GetElement(MainNs + "patternFill");
        ASSERT_FALSE(gridPatternFill.IsNull());
        EXPECT_EQ("lightGrid", gridPatternFill.GetAttribute("patternType").GetValue());
        ASSERT_FALSE(gridPatternFill.GetElement(MainNs + "fgColor").IsNull());
        ASSERT_FALSE(gridPatternFill.GetElement(MainNs + "bgColor").IsNull());
        EXPECT_EQ("FF445566", gridPatternFill.GetElement(MainNs + "fgColor").GetAttribute("rgb").GetValue());
        EXPECT_EQ("FF112233", gridPatternFill.GetElement(MainNs + "bgColor").GetAttribute("rgb").GetValue());
    }

    // Reloading must reverse bgColor back to ForegroundColor.
    Workbook loaded(path1.string());
    ASSERT_EQ(1, loaded.GetWorksheets()[0].GetConditionalFormattings().GetCount());
    auto loadedCf = loaded.GetWorksheets()[0].GetConditionalFormattings()[0];
    ASSERT_EQ(2, loadedCf.GetCount());

    const Style reloadedSolid = loadedCf[0].GetStyle();
    EXPECT_EQ(FillPattern::Solid, reloadedSolid.GetPattern());
    EXPECT_EQ(solidPink, reloadedSolid.GetForegroundColor());
    EXPECT_EQ(Color::Empty(), reloadedSolid.GetBackgroundColor());

    const Style reloadedPattern = loadedCf[1].GetStyle();
    EXPECT_EQ(FillPattern::LightGrid, reloadedPattern.GetPattern());
    EXPECT_EQ(patternFg, reloadedPattern.GetForegroundColor());
    EXPECT_EQ(patternBg, reloadedPattern.GetBackgroundColor());

    // Second save must remain idempotent.
    loaded.Save(path2.string());
    const auto stylesRoot2 = LoadXmlRoot(path2, "xl/styles.xml");
    const auto dxf0Bg = stylesRoot2.GetElement(MainNs + "dxfs")
                            .GetElements(MainNs + "dxf")[0]
                            .GetElement(MainNs + "fill")
                            .GetElement(MainNs + "patternFill")
                            .GetElement(MainNs + "bgColor");
    ASSERT_FALSE(dxf0Bg.IsNull());
    EXPECT_EQ("FFFFC7CE", dxf0Bg.GetAttribute("rgb").GetValue());
}

TEST(V267CoreAndStyleTests, ThemeIndexedColorsFontSchemeFamilyUnderlineAndQuotePrefixRoundTrip)
{
    TempDir temp("v267-theme-scheme-underline");
    const auto inputPath = temp.Path("styles-in.xlsx");
    const auto outputPath = temp.Path("styles-out.xlsx");

    const std::string stylesXml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
        "<fonts count=\"6\">"
        "  <font><sz val=\"11\"/><name val=\"Calibri\"/><family val=\"2\"/><scheme val=\"minor\"/></font>"
        "  <font><sz val=\"11\"/><name val=\"Calibri\"/><family val=\"2\"/><scheme val=\"major\"/></font>"
        "  <font><u/><sz val=\"11\"/><color theme=\"4\" tint=\"0.39997558519241921\"/><name val=\"Calibri\"/></font>"
        "  <font><u val=\"double\"/><sz val=\"11\"/><color indexed=\"10\"/><name val=\"Calibri\"/></font>"
        "  <font><u val=\"singleAccounting\"/><sz val=\"11\"/><name val=\"Calibri\"/></font>"
        "  <font><u val=\"doubleAccounting\"/><sz val=\"11\"/><name val=\"Calibri\"/></font>"
        "</fonts>"
        "<fills count=\"3\">"
        "  <fill><patternFill patternType=\"none\"/></fill>"
        "  <fill><patternFill patternType=\"gray125\"/></fill>"
        "  <fill><patternFill patternType=\"solid\"><fgColor theme=\"6\" tint=\"-0.25\"/><bgColor indexed=\"64\"/></patternFill></fill>"
        "</fills>"
        "<borders count=\"2\">"
        "  <border><left/><right/><top/><bottom/><diagonal/></border>"
        "  <border><left style=\"thin\"><color theme=\"1\"/></left><right style=\"thin\"><color indexed=\"12\"/></right><top/><bottom/><diagonal/></border>"
        "</borders>"
        "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
        "<cellXfs count=\"8\">"
        "  <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>"
        "  <xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>"
        "  <xf numFmtId=\"0\" fontId=\"2\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>"
        "  <xf numFmtId=\"0\" fontId=\"3\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>"
        "  <xf numFmtId=\"0\" fontId=\"4\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>"
        "  <xf numFmtId=\"0\" fontId=\"5\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>"
        "  <xf numFmtId=\"0\" fontId=\"0\" fillId=\"2\" borderId=\"1\" xfId=\"0\" applyFill=\"1\" applyBorder=\"1\"/>"
        "  <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" quotePrefix=\"1\"/>"
        "</cellXfs>"
        "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>"
        "</styleSheet>";

    const std::string sheetXml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
        "<sheetData>"
        "<row r=\"1\"><c r=\"A1\" s=\"0\" t=\"inlineStr\"><is><t>Minor</t></is></c></row>"
        "<row r=\"2\"><c r=\"A2\" s=\"1\" t=\"inlineStr\"><is><t>Major</t></is></c></row>"
        "<row r=\"3\"><c r=\"A3\" s=\"2\" t=\"inlineStr\"><is><t>SingleTheme</t></is></c></row>"
        "<row r=\"4\"><c r=\"A4\" s=\"3\" t=\"inlineStr\"><is><t>DoubleIndexed</t></is></c></row>"
        "<row r=\"5\"><c r=\"A5\" s=\"4\" t=\"inlineStr\"><is><t>SingleAcct</t></is></c></row>"
        "<row r=\"6\"><c r=\"A6\" s=\"5\" t=\"inlineStr\"><is><t>DoubleAcct</t></is></c></row>"
        "<row r=\"7\"><c r=\"A7\" s=\"6\" t=\"inlineStr\"><is><t>FillBorderTheme</t></is></c></row>"
        "<row r=\"8\"><c r=\"A8\" s=\"7\" t=\"inlineStr\"><is><t>QuotePrefixed</t></is></c></row>"
        "</sheetData>"
        "</worksheet>";

    Package::CreatePackage(inputPath, BuildSingleSheetPackage(sheetXml, stylesXml));

    Workbook workbook(inputPath.string());
    auto& cells = workbook.GetWorksheets()[0].GetCells();

    EXPECT_EQ(FontUnderlineType::None, cells["A1"].GetStyle().GetFont().GetUnderlineType());
    EXPECT_EQ(FontUnderlineType::Single, cells["A3"].GetStyle().GetFont().GetUnderlineType());
    EXPECT_TRUE(cells["A3"].GetStyle().GetFont().GetUnderline());
    EXPECT_EQ(FontUnderlineType::Double, cells["A4"].GetStyle().GetFont().GetUnderlineType());
    EXPECT_TRUE(cells["A4"].GetStyle().GetFont().GetUnderline());
    EXPECT_EQ(FontUnderlineType::Accounting, cells["A5"].GetStyle().GetFont().GetUnderlineType());
    EXPECT_EQ(FontUnderlineType::DoubleAccounting, cells["A6"].GetStyle().GetFont().GetUnderlineType());
    EXPECT_FALSE(cells["A1"].GetStyle().GetQuotePrefix());
    EXPECT_TRUE(cells["A8"].GetStyle().GetQuotePrefix());

    workbook.Save(outputPath.string());

    const auto outStyles = LoadXmlRoot(outputPath, "xl/styles.xml");
    const auto outSheet = LoadXmlRoot(outputPath, "xl/worksheets/sheet1.xml");
    const auto outFonts = outStyles.GetElement(MainNs + "fonts").GetElements(MainNs + "font");
    const auto outFills = outStyles.GetElement(MainNs + "fills").GetElements(MainNs + "fill");
    const auto outBorders = outStyles.GetElement(MainNs + "borders").GetElements(MainNs + "border");
    const auto outXfs = outStyles.GetElement(MainNs + "cellXfs").GetElements(MainNs + "xf");

    auto getStyleIndex = [&](std::string_view ref) -> int {
        const auto cellElem = FindCellElement(outSheet, ref);
        EXPECT_FALSE(cellElem.IsNull()) << ref;
        const auto sAttr = cellElem.GetAttribute("s");
        return sAttr.IsNull() ? 0 : std::stoi(sAttr.GetValue());
    };

    const int sA1 = getStyleIndex("A1");
    const int sA2 = getStyleIndex("A2");
    const int sA3 = getStyleIndex("A3");
    const int sA4 = getStyleIndex("A4");
    const int sA5 = getStyleIndex("A5");
    const int sA6 = getStyleIndex("A6");
    const int sA7 = getStyleIndex("A7");
    const int sA8 = getStyleIndex("A8");

    // Distinct scheme (minor vs major) and quotePrefix ("0" vs "1") must NOT be collapsed.
    EXPECT_NE(sA1, sA2);
    EXPECT_NE(sA1, sA8);

    ASSERT_LT(static_cast<std::size_t>(sA1), outXfs.size());
    ASSERT_LT(static_cast<std::size_t>(sA2), outXfs.size());
    ASSERT_LT(static_cast<std::size_t>(sA3), outXfs.size());
    ASSERT_LT(static_cast<std::size_t>(sA4), outXfs.size());
    ASSERT_LT(static_cast<std::size_t>(sA5), outXfs.size());
    ASSERT_LT(static_cast<std::size_t>(sA6), outXfs.size());
    ASSERT_LT(static_cast<std::size_t>(sA7), outXfs.size());
    ASSERT_LT(static_cast<std::size_t>(sA8), outXfs.size());

    auto fontForXf = [&](int xfIdx) -> XmlElement {
        const int fontId = std::stoi(outXfs[static_cast<std::size_t>(xfIdx)].GetAttribute("fontId").GetValue());
        EXPECT_GE(fontId, 0);
        EXPECT_LT(static_cast<std::size_t>(fontId), outFonts.size());
        return outFonts[static_cast<std::size_t>(fontId)];
    };

    const auto minorFont = fontForXf(sA1);
    const auto majorFont = fontForXf(sA2);
    ASSERT_FALSE(minorFont.GetElement(MainNs + "family").IsNull());
    EXPECT_EQ("2", minorFont.GetElement(MainNs + "family").GetAttribute("val").GetValue());
    ASSERT_FALSE(minorFont.GetElement(MainNs + "scheme").IsNull());
    EXPECT_EQ("minor", minorFont.GetElement(MainNs + "scheme").GetAttribute("val").GetValue());

    ASSERT_FALSE(majorFont.GetElement(MainNs + "family").IsNull());
    EXPECT_EQ("2", majorFont.GetElement(MainNs + "family").GetAttribute("val").GetValue());
    ASSERT_FALSE(majorFont.GetElement(MainNs + "scheme").IsNull());
    EXPECT_EQ("major", majorFont.GetElement(MainNs + "scheme").GetAttribute("val").GetValue());

    // OOXML CT_Font child order: <name> precedes <family> and <scheme>.
    const auto majorOrder = DirectChildLocalNames(majorFont);
    EXPECT_LT(FindElementOrderIndex(majorOrder, "name"), FindElementOrderIndex(majorOrder, "family"));
    EXPECT_LT(FindElementOrderIndex(majorOrder, "family"), FindElementOrderIndex(majorOrder, "scheme"));

    // Theme + tint color & single underline.
    const auto themeFont = fontForXf(sA3);
    const auto themeColor = themeFont.GetElement(MainNs + "color");
    ASSERT_FALSE(themeColor.IsNull());
    EXPECT_EQ("4", themeColor.GetAttribute("theme").GetValue());
    ASSERT_FALSE(themeColor.GetAttribute("tint").IsNull());
    EXPECT_NEAR(0.39997558519241921, std::stod(themeColor.GetAttribute("tint").GetValue()), 1e-12);
    const auto singleU = themeFont.GetElement(MainNs + "u");
    ASSERT_FALSE(singleU.IsNull());
    EXPECT_TRUE(singleU.GetAttribute("val").IsNull() || singleU.GetAttribute("val").GetValue() == "single");

    // Indexed color & double underline.
    const auto indexedFont = fontForXf(sA4);
    const auto indexedColor = indexedFont.GetElement(MainNs + "color");
    ASSERT_FALSE(indexedColor.IsNull());
    EXPECT_EQ("10", indexedColor.GetAttribute("indexed").GetValue());
    ASSERT_FALSE(indexedFont.GetElement(MainNs + "u").IsNull());
    EXPECT_EQ("double", indexedFont.GetElement(MainNs + "u").GetAttribute("val").GetValue());

    // Accounting & DoubleAccounting underline encodings.
    ASSERT_FALSE(fontForXf(sA5).GetElement(MainNs + "u").IsNull());
    EXPECT_EQ("singleAccounting", fontForXf(sA5).GetElement(MainNs + "u").GetAttribute("val").GetValue());
    ASSERT_FALSE(fontForXf(sA6).GetElement(MainNs + "u").IsNull());
    EXPECT_EQ("doubleAccounting", fontForXf(sA6).GetElement(MainNs + "u").GetAttribute("val").GetValue());

    // Fill & border theme/indexed colors.
    const int fillId7 = std::stoi(outXfs[static_cast<std::size_t>(sA7)].GetAttribute("fillId").GetValue());
    ASSERT_LT(static_cast<std::size_t>(fillId7), outFills.size());
    const auto pf7 = outFills[static_cast<std::size_t>(fillId7)].GetElement(MainNs + "patternFill");
    ASSERT_FALSE(pf7.GetElement(MainNs + "fgColor").IsNull());
    EXPECT_EQ("6", pf7.GetElement(MainNs + "fgColor").GetAttribute("theme").GetValue());
    EXPECT_NEAR(-0.25, std::stod(pf7.GetElement(MainNs + "fgColor").GetAttribute("tint").GetValue()), 1e-12);
    ASSERT_FALSE(pf7.GetElement(MainNs + "bgColor").IsNull());
    EXPECT_EQ("64", pf7.GetElement(MainNs + "bgColor").GetAttribute("indexed").GetValue());

    const int borderId7 = std::stoi(outXfs[static_cast<std::size_t>(sA7)].GetAttribute("borderId").GetValue());
    ASSERT_LT(static_cast<std::size_t>(borderId7), outBorders.size());
    const auto b7 = outBorders[static_cast<std::size_t>(borderId7)];
    ASSERT_FALSE(b7.GetElement(MainNs + "left").GetElement(MainNs + "color").IsNull());
    EXPECT_EQ("1", b7.GetElement(MainNs + "left").GetElement(MainNs + "color").GetAttribute("theme").GetValue());
    ASSERT_FALSE(b7.GetElement(MainNs + "right").GetElement(MainNs + "color").IsNull());
    EXPECT_EQ("12", b7.GetElement(MainNs + "right").GetElement(MainNs + "color").GetAttribute("indexed").GetValue());

    // QuotePrefix attribute preserved on A8's xf.
    const auto qpAttr = outXfs[static_cast<std::size_t>(sA8)].GetAttribute("quotePrefix");
    ASSERT_FALSE(qpAttr.IsNull());
    EXPECT_EQ("1", qpAttr.GetValue());

    // Reload round-trip verification.
    Workbook reloaded(outputPath.string());
    auto& reloadedCells = reloaded.GetWorksheets()[0].GetCells();
    EXPECT_EQ(FontUnderlineType::Single, reloadedCells["A3"].GetStyle().GetFont().GetUnderlineType());
    EXPECT_EQ(FontUnderlineType::Double, reloadedCells["A4"].GetStyle().GetFont().GetUnderlineType());
    EXPECT_EQ(FontUnderlineType::Accounting, reloadedCells["A5"].GetStyle().GetFont().GetUnderlineType());
    EXPECT_EQ(FontUnderlineType::DoubleAccounting, reloadedCells["A6"].GetStyle().GetFont().GetUnderlineType());
    EXPECT_FALSE(reloadedCells["A1"].GetStyle().GetQuotePrefix());
    EXPECT_TRUE(reloadedCells["A8"].GetStyle().GetQuotePrefix());
}

TEST(V267CoreAndStyleTests, RowAndColumnHighIndexStyleReindexingRoundTrip)
{
    TempDir temp("v267-row-col-reindexing");
    const auto inputPath = temp.Path("row-col-in.xlsx");
    const auto outPath1 = temp.Path("row-col-out1.xlsx");
    const auto outPath2 = temp.Path("row-col-out2.xlsx");

    // 6 <xf> entries where xf 1..3 are unused, xf 4 is used ONLY by row 4, and xf 5 ONLY by col 2.
    const std::string stylesXml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
        "<fonts count=\"6\">"
        "  <font><sz val=\"11\"/><name val=\"Calibri\"/></font>"
        "  <font><i/><sz val=\"11\"/><name val=\"Calibri\"/></font>"
        "  <font><b/><sz val=\"11\"/><name val=\"Calibri\"/></font>"
        "  <font><sz val=\"14\"/><name val=\"Calibri\"/></font>"
        "  <font><b/><sz val=\"13\"/><name val=\"Arial\"/></font>"
        "  <font><i/><sz val=\"12\"/><name val=\"Courier New\"/></font>"
        "</fonts>"
        "<fills count=\"4\">"
        "  <fill><patternFill patternType=\"none\"/></fill>"
        "  <fill><patternFill patternType=\"gray125\"/></fill>"
        "  <fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFE2EFDA\"/></patternFill></fill>"
        "  <fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFD9E1F2\"/></patternFill></fill>"
        "</fills>"
        "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
        "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
        "<cellXfs count=\"6\">"
        "  <xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>"
        "  <xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>"
        "  <xf numFmtId=\"0\" fontId=\"2\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>"
        "  <xf numFmtId=\"0\" fontId=\"3\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>"
        "  <xf numFmtId=\"4\" fontId=\"4\" fillId=\"2\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\" applyFont=\"1\" applyFill=\"1\"/>"
        "  <xf numFmtId=\"10\" fontId=\"5\" fillId=\"3\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\" applyFont=\"1\" applyFill=\"1\"/>"
        "</cellXfs>"
        "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>"
        "</styleSheet>";

    const std::string sheetXml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
        "<cols><col min=\"2\" max=\"2\" width=\"15\" customWidth=\"1\" style=\"5\"/></cols>"
        "<sheetData>"
        "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>Plain</t></is></c></row>"
        "<row r=\"4\" ht=\"22\" customHeight=\"1\" s=\"4\" customFormat=\"1\"/>"
        "</sheetData>"
        "</worksheet>";

    Package::CreatePackage(inputPath, BuildSingleSheetPackage(sheetXml, stylesXml));

    Workbook workbook(inputPath.string());
    workbook.Save(outPath1.string());

    auto verifyReindexedStyles = [&](const std::filesystem::path& savedPath) {
        const auto stylesRoot = LoadXmlRoot(savedPath, "xl/styles.xml");
        const auto sheetRoot = LoadXmlRoot(savedPath, "xl/worksheets/sheet1.xml");

        const auto fonts = stylesRoot.GetElement(MainNs + "fonts").GetElements(MainNs + "font");
        const auto fills = stylesRoot.GetElement(MainNs + "fills").GetElements(MainNs + "fill");
        const auto xfs = stylesRoot.GetElement(MainNs + "cellXfs").GetElements(MainNs + "xf");
        ASSERT_GE(xfs.size(), 3u);
        EXPECT_LT(xfs.size(), 6u);

        const auto cols = sheetRoot.GetElement(MainNs + "cols").GetElements(MainNs + "col");
        ASSERT_EQ(1u, cols.size());
        ASSERT_FALSE(cols[0].GetAttribute("style").IsNull());
        const int colStyleIdx = std::stoi(cols[0].GetAttribute("style").GetValue());
        ASSERT_GT(colStyleIdx, 0);
        ASSERT_LT(static_cast<std::size_t>(colStyleIdx), xfs.size());

        XmlElement row4;
        for (const auto& r : sheetRoot.GetElement(MainNs + "sheetData").GetElements(MainNs + "row")) {
            if (!r.GetAttribute("r").IsNull() && r.GetAttribute("r").GetValue() == "4") {
                row4 = r;
                break;
            }
        }
        ASSERT_FALSE(row4.IsNull());
        ASSERT_FALSE(row4.GetAttribute("s").IsNull());
        const int rowStyleIdx = std::stoi(row4.GetAttribute("s").GetValue());
        ASSERT_GT(rowStyleIdx, 0);
        ASSERT_LT(static_cast<std::size_t>(rowStyleIdx), xfs.size());
        EXPECT_NE(colStyleIdx, rowStyleIdx);

        // Verify column 2's re-indexed xf matches original xf 5 (Courier New 12 italic, FFD9E1F2, numFmtId 10).
        const auto& colXf = xfs[static_cast<std::size_t>(colStyleIdx)];
        EXPECT_EQ("10", colXf.GetAttribute("numFmtId").GetValue());
        const auto& colFont = fonts[static_cast<std::size_t>(std::stoi(colXf.GetAttribute("fontId").GetValue()))];
        EXPECT_EQ("Courier New", colFont.GetElement(MainNs + "name").GetAttribute("val").GetValue());
        EXPECT_FALSE(colFont.GetElement(MainNs + "i").IsNull());
        const auto& colFill = fills[static_cast<std::size_t>(std::stoi(colXf.GetAttribute("fillId").GetValue()))];
        EXPECT_EQ("FFD9E1F2", colFill.GetElement(MainNs + "patternFill").GetElement(MainNs + "fgColor").GetAttribute("rgb").GetValue());

        // Verify row 4's re-indexed xf matches original xf 4 (Arial 13 bold, FFE2EFDA, numFmtId 4).
        const auto& rowXf = xfs[static_cast<std::size_t>(rowStyleIdx)];
        EXPECT_EQ("4", rowXf.GetAttribute("numFmtId").GetValue());
        const auto& rowFont = fonts[static_cast<std::size_t>(std::stoi(rowXf.GetAttribute("fontId").GetValue()))];
        EXPECT_EQ("Arial", rowFont.GetElement(MainNs + "name").GetAttribute("val").GetValue());
        EXPECT_FALSE(rowFont.GetElement(MainNs + "b").IsNull());
        const auto& rowFill = fills[static_cast<std::size_t>(std::stoi(rowXf.GetAttribute("fillId").GetValue()))];
        EXPECT_EQ("FFE2EFDA", rowFill.GetElement(MainNs + "patternFill").GetElement(MainNs + "fgColor").GetAttribute("rgb").GetValue());
    };

    verifyReindexedStyles(outPath1);

    // Reloading in StrictMode proves the re-indexed row/column style indices are valid and in-range.
    LoadOptions strictOptions;
    strictOptions.SetStrictMode(true);
    Workbook reloaded(outPath1.string(), strictOptions);
    EXPECT_DOUBLE_EQ(22.0, reloaded.GetWorksheets()[0].GetCells().GetRows()[3].GetHeight().value_or(0.0));
    EXPECT_DOUBLE_EQ(15.0, reloaded.GetWorksheets()[0].GetCells().GetColumns()[1].GetWidth().value_or(0.0));

    reloaded.Save(outPath2.string());
    verifyReindexedStyles(outPath2);
}

TEST(V267CoreAndStyleTests, SharedStringsCountsAndFuriganaPhoneticSkipping)
{
    TempDir temp("v267-sst-furigana");

    // Part 1: SST count vs uniqueCount when duplicate strings exist.
    {
        const auto outPath = temp.Path("sst-counts.xlsx");
        Workbook workbook;
        auto& cells = workbook.GetWorksheets()[0].GetCells();
        cells["A1"].PutValue("Apple");
        cells["A2"].PutValue("Apple");
        cells["A3"].PutValue("Orange");

        SaveOptions options;
        options.SetUseSharedStrings(true);
        workbook.Save(outPath.string(), options);

        const auto sstRoot = LoadXmlRoot(outPath, "xl/sharedStrings.xml");
        ASSERT_FALSE(sstRoot.GetAttribute("count").IsNull());
        ASSERT_FALSE(sstRoot.GetAttribute("uniqueCount").IsNull());
        EXPECT_EQ("3", sstRoot.GetAttribute("count").GetValue());
        EXPECT_EQ("2", sstRoot.GetAttribute("uniqueCount").GetValue());
    }

    // Part 2: Phonetic runs (<rPh>) must be skipped when reading shared and inline strings.
    {
        const auto inPath = temp.Path("furigana-in.xlsx");
        // UTF-8 byte literals avoid host codepage issues on Windows MSVC without /utf-8.
        const std::string tokyo = "\xE6\x9D\xB1\xE4\xBA\xAC";
        const std::string tokyoKana = "\xE3\x83\x88\xE3\x82\xA6\xE3\x82\xAD\xE3\x83\xA7\xE3\x82\xA6";
        const std::string nihon = "\xE6\x97\xA5\xE6\x9C\xAC";
        const std::string go = "\xE8\xAA\x9E";
        const std::string nihonKana = "\xE3\x83\x8B\xE3\x83\x9B\xE3\x83\xB3";
        const std::string osaka = "\xE5\xA4\xA7\xE9\x98\xAA";
        const std::string osakaKana = "\xE3\x82\xAA\xE3\x82\xAA\xE3\x82\xB5\xE3\x82\xAB";

        const std::string sstXml =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"2\" uniqueCount=\"2\">"
            "<si><t>" + tokyo + "</t><rPh sb=\"0\" eb=\"2\"><t>" + tokyoKana + "</t></rPh><phoneticPr fontId=\"1\"/></si>"
            "<si><r><t>" + nihon + "</t></r><r><t>" + go + "</t></r><rPh sb=\"0\" eb=\"2\"><t>" + nihonKana + "</t></rPh></si>"
            "</sst>";

        const std::string sheetXml =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
            "<sheetData>"
            "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c></row>"
            "<row r=\"2\"><c r=\"A2\" t=\"s\"><v>1</v></c></row>"
            "<row r=\"3\"><c r=\"A3\" t=\"inlineStr\"><is><t>" + osaka + "</t><rPh sb=\"0\" eb=\"2\"><t>" + osakaKana + "</t></rPh></is></c></row>"
            "</sheetData>"
            "</worksheet>";

        Package::CreatePackage(inPath, BuildSingleSheetPackage(sheetXml, {}, sstXml));

        Workbook loaded(inPath.string());
        auto& cells = loaded.GetWorksheets()[0].GetCells();
        EXPECT_EQ(tokyo, cells["A1"].GetStringValue());
        EXPECT_EQ(nihon + go, cells["A2"].GetStringValue());
        EXPECT_EQ(osaka, cells["A3"].GetStringValue());
    }
}

TEST(V267CoreAndStyleTests, WorksheetXsdOrderSheetFormatPrViewsSelectionAndProtection)
{
    TempDir temp("v267-worksheet-xsd-views-protection");

    // 1. Strict CT_Worksheet XSD element order: <conditionalFormatting> -> <dataValidations> -> <hyperlinks>.
    {
        const auto orderPath = temp.Path("xsd-order.xlsx");
        Workbook workbook;
        auto& sheet = workbook.GetWorksheets()[0];
        sheet.SetTabColor(Color::FromArgb(255, 0, 112, 192));
        sheet.SetZoom(90);
        sheet.GetCells().GetColumns()[0].SetWidth(14.0);
        sheet.GetCells()["A1"].PutValue(10);
        sheet.GetCells()["B1"].PutValue("Open");
        sheet.GetCells()["C1"].PutValue("Link");
        sheet.Protect();
        sheet.GetAutoFilter().SetRange("A1:B3");
        sheet.GetCells().Merge(0, 3, 2, 2);

        auto cf = sheet.GetConditionalFormattings()[sheet.GetConditionalFormattings().Add()];
        cf.AddArea(CellArea::CreateCellArea("A1", "A3"));
        auto cond = cf[cf.AddCondition(FormatConditionType::CellValue, OperatorType::GreaterThan, "5", "")];
        auto condStyle = cond.GetStyle();
        condStyle.SetPattern(FillPattern::Solid);
        condStyle.SetForegroundColor(Color::FromArgb(255, 198, 239, 206));
        cond.SetStyle(condStyle);

        auto validation = sheet.GetValidations()[sheet.GetValidations().Add(CellArea::CreateCellArea("B1", "B3"))];
        validation.SetType(ValidationType::List);
        validation.SetFormula1("\"Open,Closed\"");

        sheet.GetHyperlinks().Add("C1", 1, 1, "https://example.com");
        sheet.GetPageSetup().SetLeftMargin(0.5);

        workbook.Save(orderPath.string());

        const auto wsRoot = LoadXmlRoot(orderPath, "xl/worksheets/sheet1.xml");
        const auto order = DirectChildLocalNames(wsRoot);

        const auto idxSheetPr = FindElementOrderIndex(order, "sheetPr");
        const auto idxDimension = FindElementOrderIndex(order, "dimension");
        const auto idxSheetViews = FindElementOrderIndex(order, "sheetViews");
        const auto idxCols = FindElementOrderIndex(order, "cols");
        const auto idxSheetData = FindElementOrderIndex(order, "sheetData");
        const auto idxSheetProtection = FindElementOrderIndex(order, "sheetProtection");
        const auto idxAutoFilter = FindElementOrderIndex(order, "autoFilter");
        const auto idxMergeCells = FindElementOrderIndex(order, "mergeCells");
        const auto idxCF = FindElementOrderIndex(order, "conditionalFormatting");
        const auto idxDV = FindElementOrderIndex(order, "dataValidations");
        const auto idxHyperlinks = FindElementOrderIndex(order, "hyperlinks");
        const auto idxPageMargins = FindElementOrderIndex(order, "pageMargins");

        ASSERT_GE(idxSheetPr, 0);
        ASSERT_GE(idxCF, 0);
        ASSERT_GE(idxDV, 0);
        ASSERT_GE(idxHyperlinks, 0);
        ASSERT_GE(idxPageMargins, 0);

        EXPECT_LT(idxSheetPr, idxDimension);
        EXPECT_LT(idxDimension, idxSheetViews);
        EXPECT_LT(idxSheetViews, idxCols);
        EXPECT_LT(idxCols, idxSheetData);
        EXPECT_LT(idxSheetData, idxSheetProtection);
        EXPECT_LT(idxSheetProtection, idxAutoFilter);
        EXPECT_LT(idxAutoFilter, idxMergeCells);
        EXPECT_LT(idxMergeCells, idxCF);
        EXPECT_LT(idxCF, idxDV);
        EXPECT_LT(idxDV, idxHyperlinks);
        EXPECT_LT(idxHyperlinks, idxPageMargins);
    }

    // 2. <sheetFormatPr>, <sheetViews>/<selection>, and <sheetProtection> round-trip semantics.
    {
        const auto inPath = temp.Path("views-prot-in.xlsx");
        const auto outPath = temp.Path("views-prot-out.xlsx");

        const std::string sheet1Xml =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
            "<sheetViews>"
            "  <sheetView tabSelected=\"1\" view=\"pageBreakPreview\" topLeftCell=\"B4\" workbookViewId=\"0\">"
            "    <selection activeCell=\"C5\" sqref=\"C5:D8\"/>"
            "  </sheetView>"
            "</sheetViews>"
            "<sheetFormatPr baseColWidth=\"10\" defaultColWidth=\"11.42578125\" defaultRowHeight=\"15.75\" customHeight=\"1\"/>"
            "<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>"
            "<sheetProtection selectLockedCells=\"1\" selectUnlockedCells=\"1\"/>"
            "</worksheet>";

        const std::string sheet2Xml =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
            "<sheetFormatPr baseColWidth=\"10\"/>"
            "<sheetData><row r=\"1\"><c r=\"A1\"><v>2</v></c></row></sheetData>"
            "<sheetProtection objects=\"1\" scenarios=\"1\"/>"
            "</worksheet>";

        Package::CreatePackage(inPath, {
            {"[Content_Types].xml",
             "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
             "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
             "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
             "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
             "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
             "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
             "<Override PartName=\"/xl/worksheets/sheet2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
             "</Types>"},
            {"_rels/.rels", kMinimalRootRels},
            {"xl/workbook.xml",
             "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
             "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
             "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
             "<sheets>"
             "<sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/>"
             "<sheet name=\"Sheet2\" sheetId=\"2\" r:id=\"rId2\"/>"
             "</sheets>"
             "</workbook>"},
            {"xl/_rels/workbook.xml.rels",
             "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
             "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
             "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
             "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet2.xml\"/>"
             "</Relationships>"},
            {"xl/worksheets/sheet1.xml", sheet1Xml},
            {"xl/worksheets/sheet2.xml", sheet2Xml},
        });

        Workbook loaded(inPath.string());
        // Sheet1 has only selectLockedCells/selectUnlockedCells without sheet="1" -> NOT effective protection.
        const auto& prot1 = loaded.GetWorksheets()[0].GetProtection();
        EXPECT_FALSE(prot1.GetIsProtected());
        EXPECT_TRUE(prot1.GetSelectLockedCells());
        EXPECT_TRUE(prot1.GetSelectUnlockedCells());

        // Sheet2 has objects="1" and scenarios="1" -> effective worksheet protection is active in .NET 26.7.0.
        const auto& prot2 = loaded.GetWorksheets()[1].GetProtection();
        EXPECT_TRUE(prot2.GetIsProtected());
        EXPECT_TRUE(prot2.GetObjects());
        EXPECT_TRUE(prot2.GetScenarios());

        loaded.Save(outPath.string());

        const auto outSheet1 = LoadXmlRoot(outPath, "xl/worksheets/sheet1.xml");
        const auto outView = outSheet1.GetElement(MainNs + "sheetViews").GetElement(MainNs + "sheetView");
        ASSERT_FALSE(outView.IsNull());
        EXPECT_EQ("1", outView.GetAttribute("tabSelected").GetValue());
        EXPECT_EQ("pageBreakPreview", outView.GetAttribute("view").GetValue());
        EXPECT_EQ("B4", outView.GetAttribute("topLeftCell").GetValue());
        EXPECT_EQ("0", outView.GetAttribute("workbookViewId").GetValue());

        const auto outSelection = outView.GetElement(MainNs + "selection");
        ASSERT_FALSE(outSelection.IsNull());
        EXPECT_EQ("C5", outSelection.GetAttribute("activeCell").GetValue());
        EXPECT_EQ("C5:D8", outSelection.GetAttribute("sqref").GetValue());

        const auto fmt1 = outSheet1.GetElement(MainNs + "sheetFormatPr");
        ASSERT_FALSE(fmt1.IsNull());
        EXPECT_EQ("10", fmt1.GetAttribute("baseColWidth").GetValue());
        ASSERT_FALSE(fmt1.GetAttribute("defaultColWidth").IsNull());
        EXPECT_NEAR(11.4258, std::stod(fmt1.GetAttribute("defaultColWidth").GetValue()), 1e-3);
        ASSERT_FALSE(fmt1.GetAttribute("defaultRowHeight").IsNull());
        EXPECT_DOUBLE_EQ(15.75, std::stod(fmt1.GetAttribute("defaultRowHeight").GetValue()));
        EXPECT_EQ("1", fmt1.GetAttribute("customHeight").GetValue());

        const auto outProt1 = outSheet1.GetElement(MainNs + "sheetProtection");
        ASSERT_FALSE(outProt1.IsNull());
        EXPECT_TRUE(outProt1.GetAttribute("sheet").IsNull());
        EXPECT_EQ("1", outProt1.GetAttribute("selectLockedCells").GetValue());
        EXPECT_EQ("1", outProt1.GetAttribute("selectUnlockedCells").GetValue());

        // Sheet2 omitted defaultRowHeight on input; writer must guarantee defaultRowHeight="15".
        const auto outSheet2 = LoadXmlRoot(outPath, "xl/worksheets/sheet2.xml");
        const auto fmt2 = outSheet2.GetElement(MainNs + "sheetFormatPr");
        ASSERT_FALSE(fmt2.IsNull());
        EXPECT_EQ("10", fmt2.GetAttribute("baseColWidth").GetValue());
        ASSERT_FALSE(fmt2.GetAttribute("defaultRowHeight").IsNull());
        EXPECT_EQ("15", fmt2.GetAttribute("defaultRowHeight").GetValue());
    }
}

TEST(V267CoreAndStyleTests, RawThemeXmlWithBomAndExternalLinksRoundTripAndContiguousRIds)
{
    TempDir temp("v267-theme-extlinks");
    const auto inPath = temp.Path("theme-ext-in.xlsx");
    const auto outPath1 = temp.Path("theme-ext-out1.xlsx");
    const auto outPath2 = temp.Path("theme-ext-out2.xlsx");

    const std::string themeXmlBody =
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"Custom Office Theme\">"
        "<a:themeElements>"
        "<a:clrScheme name=\"CustomColors\"/>"
        "</a:themeElements>"
        "</a:theme>";
    const std::string themeXmlWithBom = std::string("\xEF\xBB\xBF") + themeXmlBody;

    const std::string extLink1Xml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<externalLink xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
        "<externalBook r:id=\"rId1\"><sheetNames><sheetName val=\"RefOne\"/></sheetNames></externalBook>"
        "</externalLink>";

    const std::string extLink1Rels =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath\" Target=\"BookOne.xlsx\" TargetMode=\"External\"/>"
        "</Relationships>";

    const std::string extLink2Xml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<externalLink xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
        "<externalBook r:id=\"rId1\"><sheetNames><sheetName val=\"RefTwo\"/></sheetNames></externalBook>"
        "</externalLink>";

    const std::string extLink2Rels =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath\" Target=\"BookTwo.xlsx\" TargetMode=\"External\"/>"
        "</Relationships>";

    // Numeric-only sheets so xl/sharedStrings.xml is NOT emitted on save.
    const std::string sheet1Xml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
        "<sheetData><row r=\"1\"><c r=\"A1\"><v>100</v></c></row></sheetData>"
        "</worksheet>";
    const std::string sheet2Xml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
        "<sheetData><row r=\"1\"><c r=\"A1\"><v>200</v></c></row></sheetData>"
        "</worksheet>";

    Package::CreatePackage(inPath, {
        {"[Content_Types].xml",
         "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
         "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
         "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
         "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
         "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
         "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
         "<Override PartName=\"/xl/worksheets/sheet2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
         "<Override PartName=\"/xl/theme/theme1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>"
         "<Override PartName=\"/xl/externalLinks/externalLink1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml\"/>"
         "<Override PartName=\"/xl/externalLinks/externalLink2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml\"/>"
         "</Types>"},
        {"_rels/.rels", kMinimalRootRels},
        {"xl/workbook.xml",
         "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
         "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
         "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
         "<sheets>"
         "<sheet name=\"First\" sheetId=\"1\" r:id=\"rId1\"/>"
         "<sheet name=\"Second\" sheetId=\"2\" r:id=\"rId2\"/>"
         "</sheets>"
         "<externalReferences>"
         "<externalReference r:id=\"rId10\"/>"
         "<externalReference r:id=\"rId11\"/>"
         "</externalReferences>"
         "<definedNames>"
         "<definedName name=\"TotalCell\">First!$A$1</definedName>"
         "</definedNames>"
         "</workbook>"},
        {"xl/_rels/workbook.xml.rels",
         "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
         "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
         "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
         "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet2.xml\"/>"
         "<Relationship Id=\"rId9\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"theme/theme1.xml\"/>"
         "<Relationship Id=\"rId10\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink\" Target=\"externalLinks/externalLink1.xml\"/>"
         "<Relationship Id=\"rId11\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink\" Target=\"externalLinks/externalLink2.xml\"/>"
         "</Relationships>"},
        {"xl/worksheets/sheet1.xml", sheet1Xml},
        {"xl/worksheets/sheet2.xml", sheet2Xml},
        {"xl/theme/theme1.xml", themeXmlWithBom},
        {"xl/externalLinks/externalLink1.xml", extLink1Xml},
        {"xl/externalLinks/_rels/externalLink1.xml.rels", extLink1Rels},
        {"xl/externalLinks/externalLink2.xml", extLink2Xml},
        {"xl/externalLinks/_rels/externalLink2.xml.rels", extLink2Rels},
    });

    auto verifySavedPackage = [&](const std::filesystem::path& savedPath) {
        EXPECT_FALSE(Package::EntryExists(savedPath, "xl/sharedStrings.xml"));
        ASSERT_TRUE(Package::EntryExists(savedPath, "xl/styles.xml"));
        ASSERT_TRUE(Package::EntryExists(savedPath, "xl/theme/theme1.xml"));
        ASSERT_TRUE(Package::EntryExists(savedPath, "xl/externalLinks/externalLink1.xml"));
        ASSERT_TRUE(Package::EntryExists(savedPath, "xl/externalLinks/_rels/externalLink1.xml.rels"));
        ASSERT_TRUE(Package::EntryExists(savedPath, "xl/externalLinks/externalLink2.xml"));
        ASSERT_TRUE(Package::EntryExists(savedPath, "xl/externalLinks/_rels/externalLink2.xml.rels"));

        const std::string savedTheme = Package::ReadEntryText(savedPath, "xl/theme/theme1.xml");
        EXPECT_TRUE(Contains(savedTheme, "Custom Office Theme"));
        EXPECT_TRUE(Contains(savedTheme, "CustomColors"));

        EXPECT_TRUE(Contains(Package::ReadEntryText(savedPath, "xl/externalLinks/externalLink1.xml"), "RefOne"));
        EXPECT_TRUE(Contains(Package::ReadEntryText(savedPath, "xl/externalLinks/_rels/externalLink1.xml.rels"), "BookOne.xlsx"));
        EXPECT_TRUE(Contains(Package::ReadEntryText(savedPath, "xl/externalLinks/externalLink2.xml"), "RefTwo"));
        EXPECT_TRUE(Contains(Package::ReadEntryText(savedPath, "xl/externalLinks/_rels/externalLink2.xml.rels"), "BookTwo.xlsx"));

        // Verify <externalReferences> sits strictly between <sheets> and <definedNames> with rId5 & rId6.
        const auto wbRoot = LoadXmlRoot(savedPath, "xl/workbook.xml");
        const auto wbOrder = DirectChildLocalNames(wbRoot);
        const auto idxSheets = FindElementOrderIndex(wbOrder, "sheets");
        const auto idxExtRefs = FindElementOrderIndex(wbOrder, "externalReferences");
        const auto idxDefinedNames = FindElementOrderIndex(wbOrder, "definedNames");
        ASSERT_GE(idxSheets, 0);
        ASSERT_GE(idxExtRefs, 0);
        ASSERT_GE(idxDefinedNames, 0);
        EXPECT_LT(idxSheets, idxExtRefs);
        EXPECT_LT(idxExtRefs, idxDefinedNames);

        const auto extRefs = wbRoot.GetElement(MainNs + "externalReferences").GetElements(MainNs + "externalReference");
        ASSERT_EQ(2u, extRefs.size());
        EXPECT_EQ("rId5", extRefs[0].GetAttribute(RelNs + "id").GetValue());
        EXPECT_EQ("rId6", extRefs[1].GetAttribute(RelNs + "id").GetValue());

        // Verify exact contiguous workbook rIds: rId1..rId2 sheets, rId3 styles, rId4 theme, rId5..rId6 externalLinks.
        const auto relsRoot = LoadXmlRoot(savedPath, "xl/_rels/workbook.xml.rels");
        const auto rels = relsRoot.GetElements(PkgRelNs + "Relationship");
        ASSERT_EQ(6u, rels.size());

        std::map<std::string, std::string> relTargets;
        for (const auto& rel : rels) {
            relTargets[rel.GetAttribute("Id").GetValue()] = rel.GetAttribute("Target").GetValue();
        }
        EXPECT_EQ("worksheets/sheet1.xml", relTargets["rId1"]);
        EXPECT_EQ("worksheets/sheet2.xml", relTargets["rId2"]);
        EXPECT_EQ("styles.xml", relTargets["rId3"]);
        EXPECT_EQ("theme/theme1.xml", relTargets["rId4"]);
        EXPECT_EQ("externalLinks/externalLink1.xml", relTargets["rId5"]);
        EXPECT_EQ("externalLinks/externalLink2.xml", relTargets["rId6"]);

        // Verify [Content_Types].xml overrides.
        const auto ctRoot = LoadXmlRoot(savedPath, "[Content_Types].xml");
        std::map<std::string, std::string> overrides;
        for (const auto& ov : ctRoot.GetElements(ContentTypeNs + "Override")) {
            overrides[ov.GetAttribute("PartName").GetValue()] = ov.GetAttribute("ContentType").GetValue();
        }
        EXPECT_EQ("application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml", overrides["/xl/styles.xml"]);
        EXPECT_EQ("application/vnd.openxmlformats-officedocument.theme+xml", overrides["/xl/theme/theme1.xml"]);
        EXPECT_EQ("application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml", overrides["/xl/externalLinks/externalLink1.xml"]);
        EXPECT_EQ("application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml", overrides["/xl/externalLinks/externalLink2.xml"]);
    };

    Workbook wb1(inPath.string());
    wb1.Save(outPath1.string());
    verifySavedPackage(outPath1);

    // Second round-trip confirms theme & external link preservation is idempotent.
    Workbook wb2(outPath1.string());
    wb2.Save(outPath2.string());
    verifySavedPackage(outPath2);
}
