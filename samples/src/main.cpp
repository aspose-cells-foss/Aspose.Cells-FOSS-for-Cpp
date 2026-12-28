#include <cstdint>
#include <filesystem>
#include <iostream>
#include <string>
#include <vector>

#include "aspose/cells_foss/AutoShapeType.h"
#include "aspose/cells_foss/Cell.h"
#include "aspose/cells_foss/Chart.h"
#include "aspose/cells_foss/ChartCollection.h"
#include "aspose/cells_foss/ChartType.h"
#include "aspose/cells_foss/Color.h"
#include "aspose/cells_foss/Column.h"
#include "aspose/cells_foss/ColumnCollection.h"
#include "aspose/cells_foss/Comment.h"
#include "aspose/cells_foss/CommentCollection.h"
#include "aspose/cells_foss/Font.h"
#include "aspose/cells_foss/ListColumn.h"
#include "aspose/cells_foss/ListColumnCollection.h"
#include "aspose/cells_foss/ListObject.h"
#include "aspose/cells_foss/ListObjectCollection.h"
#include "aspose/cells_foss/PageOrientationType.h"
#include "aspose/cells_foss/PageSetup.h"
#include "aspose/cells_foss/Picture.h"
#include "aspose/cells_foss/PictureCollection.h"
#include "aspose/cells_foss/Shape.h"
#include "aspose/cells_foss/ShapeCollection.h"
#include "aspose/cells_foss/Style.h"
#include "aspose/cells_foss/StyleFlag.h"
#include "aspose/cells_foss/TableStyleType.h"
#include "aspose/cells_foss/TotalsCalculation.h"
#include "aspose/cells_foss/Workbook.h"
#include "aspose/cells_foss/Worksheet.h"
#include "aspose/cells_foss/WorksheetCollection.h"

using namespace Aspose::Cells_FOSS;

namespace {

std::uint32_t StepCrc32(std::uint32_t crc, std::uint8_t b)
{
    crc ^= b;
    for (int i = 0; i < 8; ++i) {
        crc = (crc & 1u) ? ((crc >> 1) ^ 0xEDB88320u) : (crc >> 1);
    }
    return crc;
}

void AppendPngChunk(std::vector<std::uint8_t>& out, const char type[4], const std::vector<std::uint8_t>& data)
{
    const auto len = static_cast<std::uint32_t>(data.size());
    out.push_back(static_cast<std::uint8_t>((len >> 24) & 0xFF));
    out.push_back(static_cast<std::uint8_t>((len >> 16) & 0xFF));
    out.push_back(static_cast<std::uint8_t>((len >> 8) & 0xFF));
    out.push_back(static_cast<std::uint8_t>(len & 0xFF));
    std::uint32_t crc = 0xFFFFFFFFu;
    for (int i = 0; i < 4; ++i) {
        const auto b = static_cast<std::uint8_t>(type[i]);
        out.push_back(b);
        crc = StepCrc32(crc, b);
    }
    for (std::uint8_t b : data) {
        out.push_back(b);
        crc = StepCrc32(crc, b);
    }
    crc = ~crc;
    out.push_back(static_cast<std::uint8_t>((crc >> 24) & 0xFF));
    out.push_back(static_cast<std::uint8_t>((crc >> 16) & 0xFF));
    out.push_back(static_cast<std::uint8_t>((crc >> 8) & 0xFF));
    out.push_back(static_cast<std::uint8_t>(crc & 0xFF));
}

std::vector<std::uint8_t> CreateSamplePng()
{
    // Valid 24x24 RGB PNG badge (navy border with bright gold interior).
    constexpr int w = 24, h = 24;
    std::vector<std::uint8_t> raw;
    raw.reserve(h * (1 + w * 3));
    for (int y = 0; y < h; ++y) {
        raw.push_back(0);
        for (int x = 0; x < w; ++x) {
            const bool border = (x < 3 || x >= w - 3 || y < 3 || y >= h - 3);
            raw.push_back(border ? 34 : 245);
            raw.push_back(border ? 120 : 185);
            raw.push_back(border ? 212 : 45);
        }
    }
    std::vector<std::uint8_t> z = {0x78, 0x01, 0x01};
    const auto len = static_cast<std::uint16_t>(raw.size());
    const auto nlen = static_cast<std::uint16_t>(~len);
    z.push_back(static_cast<std::uint8_t>(len & 0xFF));
    z.push_back(static_cast<std::uint8_t>((len >> 8) & 0xFF));
    z.push_back(static_cast<std::uint8_t>(nlen & 0xFF));
    z.push_back(static_cast<std::uint8_t>((nlen >> 8) & 0xFF));
    z.insert(z.end(), raw.begin(), raw.end());
    std::uint32_t s1 = 1, s2 = 0;
    for (std::uint8_t b : raw) {
        s1 = (s1 + b) % 65521u;
        s2 = (s2 + s1) % 65521u;
    }
    const std::uint32_t adler = (s2 << 16) | s1;
    z.push_back(static_cast<std::uint8_t>((adler >> 24) & 0xFF));
    z.push_back(static_cast<std::uint8_t>((adler >> 16) & 0xFF));
    z.push_back(static_cast<std::uint8_t>((adler >> 8) & 0xFF));
    z.push_back(static_cast<std::uint8_t>(adler & 0xFF));

    std::vector<std::uint8_t> png = {0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A};
    AppendPngChunk(png, "IHDR", {0, 0, 0, w, 0, 0, 0, h, 8, 2, 0, 0, 0});
    AppendPngChunk(png, "IDAT", z);
    AppendPngChunk(png, "IEND", {});
    return png;
}

}  // namespace

int main()
{
    const auto root = std::filesystem::path(ASPOSE_CELLS_FOSS_SAMPLES_OUTPUT_DIR);
    if (!std::filesystem::exists(root)) {
        std::filesystem::create_directories(root);
    }

    Workbook workbook;
    Worksheet& sheet = workbook.GetWorksheets()[0];
    sheet.SetName("Products");

    sheet.GetCells()["A1"].PutValue("Product");
    sheet.GetCells()["B1"].PutValue("Units");
    sheet.GetCells()["C1"].PutValue("Revenue");

    sheet.GetCells()["A2"].PutValue("Apple");
    sheet.GetCells()["B2"].PutValue(120);
    sheet.GetCells()["C2"].PutValue(358.80);

    sheet.GetCells()["A3"].PutValue("Orange");
    sheet.GetCells()["B3"].PutValue(95);
    sheet.GetCells()["C3"].PutValue(189.05);

    sheet.GetCells()["A4"].PutValue("Mango");
    sheet.GetCells()["B4"].PutValue(150);
    sheet.GetCells()["C4"].PutValue(525.00);

    Style headerStyle = sheet.GetCells()["A1"].GetStyle();
    headerStyle.GetFont().SetIsBold(true);
    headerStyle.GetFont().SetColor(Color::FromArgb(255, 255, 255, 255));
    headerStyle.SetPattern(FillPattern::Solid);
    headerStyle.SetForegroundColor(Color::FromArgb(255, 34, 120, 212));
    sheet.GetCells()["A1"].SetStyle(headerStyle);
    sheet.GetCells()["B1"].SetStyle(headerStyle);
    sheet.GetCells()["C1"].SetStyle(headerStyle);

    Style currencyStyle;
    currencyStyle.SetNumberFormat("$#,##0.00");
    StyleFlag numFmtOnly;
    numFmtOnly.SetNumberFormat(true);
    sheet.GetCells()["C2"].SetStyle(currencyStyle, numFmtOnly);
    sheet.GetCells()["C3"].SetStyle(currencyStyle, numFmtOnly);
    sheet.GetCells()["C4"].SetStyle(currencyStyle, numFmtOnly);
    sheet.GetCells()["C5"].SetStyle(currencyStyle, numFmtOnly);

    sheet.GetCells().GetColumns()[0].SetWidth(14.0);
    sheet.GetCells().GetColumns()[1].SetWidth(11.0);
    sheet.GetCells().GetColumns()[2].SetWidth(14.0);

    // Excel Table (ListObject) with totals row
    const int tableIdx = sheet.GetListObjects().Add("A1", "C4", true);
    ListObject table = sheet.GetListObjects()[tableIdx];
    table.SetDisplayName("ProductSales");
    table.SetTableStyleType(TableStyleType::TableStyleMedium2);
    table.SetShowTotals(true);
    table.GetListColumns()[0].SetTotalsRowLabel("Total");
    table.GetListColumns()[1].SetTotalsCalculation(TotalsCalculation::Sum);
    table.GetListColumns()[2].SetTotalsCalculation(TotalsCalculation::Sum);

    // Legacy VML cell comment anchored below drawings so its callout box does not cover shapes
    Comment note = sheet.GetComments().Add("C4");
    note.SetAuthor("Sales Ops");
    note.SetNote("Top revenue SKU in Q2.");
    note.SetIsVisible(true);
    note.SetWidth(160);
    note.SetHeight(55);

    // Picture, AutoShape, and Chart positioned cleanly to the right without comment overlap
    const int picIdx = sheet.GetPictures().Add(0, 6, 3, 8, CreateSamplePng());
    sheet.GetPictures()[picIdx].SetName("BrandLogo");

    const int shapeIdx = sheet.GetShapes().Add(0, 9, 3, 11, AutoShapeType::RoundedRectangle);
    sheet.GetShapes()[shapeIdx].SetName("HighlightBanner");

    sheet.GetCharts().Add(ChartType::Column, "Products!$C$2:$C$4", 8, 4, 20, 11);

    sheet.GetPageSetup().SetOrientation(PageOrientationType::Landscape);
    sheet.GetPageSetup().SetFitToPagesWide(1);
    sheet.GetPageSetup().SetFitToPagesTall(1);

    const std::string outputPath = (root / "products.xlsx").string();
    workbook.Save(outputPath);

    Workbook reloaded(outputPath);
    Worksheet& loadedSheet = reloaded.GetWorksheets()["Products"];
    std::cout << "Saved: " << outputPath << "\n"
              << "Tables: " << loadedSheet.GetListObjects().GetCount()
              << ", Comments: " << loadedSheet.GetComments().GetCount()
              << ", Pictures: " << loadedSheet.GetPictures().GetCount()
              << ", Shapes: " << loadedSheet.GetShapes().GetCount()
              << ", Charts: " << loadedSheet.GetCharts().GetCount() << std::endl;

    return 0;
}
