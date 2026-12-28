#include <gtest/gtest.h>

#include "Support/PackageTestSupport.h"
#include "Support/TestSupport.h"

#include "aspose/cells_foss/AutoShapeType.h"
#include "aspose/cells_foss/Cell.h"
#include "aspose/cells_foss/Cells.h"
#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/Chart.h"
#include "aspose/cells_foss/ChartCollection.h"
#include "aspose/cells_foss/ChartType.h"
#include "aspose/cells_foss/Comment.h"
#include "aspose/cells_foss/CommentCollection.h"
#include "aspose/cells_foss/Hyperlink.h"
#include "aspose/cells_foss/HyperlinkCollection.h"
#include "aspose/cells_foss/ImageType.h"
#include "aspose/cells_foss/ListObject.h"
#include "aspose/cells_foss/ListObjectCollection.h"
#include "aspose/cells_foss/LoadDiagnostics.h"
#include "aspose/cells_foss/LoadIssue.h"
#include "aspose/cells_foss/Picture.h"
#include "aspose/cells_foss/PictureCollection.h"
#include "aspose/cells_foss/Shape.h"
#include "aspose/cells_foss/ShapeCollection.h"
#include "aspose/cells_foss/UnsupportedFeatureException.h"
#include "aspose/cells_foss/Workbook.h"
#include "aspose/cells_foss/Worksheet.h"
#include "aspose/cells_foss/WorksheetCollection.h"
#include "aspose/cells_foss/XmlDocument.h"
#include "aspose/cells_foss/XmlElement.h"
#include "aspose/cells_foss/ZipArchive.h"

#include <algorithm>
#include <array>
#include <cstddef>
#include <cstdint>
#include <filesystem>
#include <map>
#include <sstream>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

namespace {

using namespace Aspose::Cells_FOSS;
using namespace Aspose::Cells_FOSS::Tests;

const XNamespace MainNs("http://schemas.openxmlformats.org/spreadsheetml/2006/main");
const XNamespace RelNs("http://schemas.openxmlformats.org/officeDocument/2006/relationships");
const XNamespace PkgRelNs("http://schemas.openxmlformats.org/package/2006/relationships");
const XNamespace ContentTypeNs("http://schemas.openxmlformats.org/package/2006/content-types");
const XNamespace XdrNs("http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing");
const XNamespace DrawingMainNs("http://schemas.openxmlformats.org/drawingml/2006/main");
const XNamespace ChartNs("http://schemas.openxmlformats.org/drawingml/2006/chart");
const XNamespace ChartExNs("http://schemas.microsoft.com/office/drawing/2014/chartex");
const XNamespace A14Ns("http://schemas.microsoft.com/office/drawing/2014/main");

constexpr const char* kMinimalRootRels =
    "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>"
    "</Relationships>";

constexpr const char* kHyperlinkRelType =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
constexpr const char* kTableRelType =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";
constexpr const char* kDrawingRelType =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
constexpr const char* kCommentsRelType =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
constexpr const char* kVmlDrawingRelType =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";
constexpr const char* kImageRelType =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
constexpr const char* kChartRelType =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
constexpr const char* kChartExRelType =
    "http://schemas.microsoft.com/office/2014/relationships/chartEx";
constexpr const char* kChartStyleRelType =
    "http://schemas.microsoft.com/office/2011/relationships/chartStyle";
constexpr const char* kChartColorStyleRelType =
    "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle";
constexpr const char* kChartUserShapesRelType =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes";

constexpr const char* kDrawingContentType =
    "application/vnd.openxmlformats-officedocument.drawing+xml";
constexpr const char* kChartContentType =
    "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
constexpr const char* kChartExContentType =
    "application/vnd.ms-office.chartex+xml";
constexpr const char* kChartStyleContentType =
    "application/vnd.ms-office.chartstyle+xml";
constexpr const char* kChartColorStyleContentType =
    "application/vnd.ms-office.chartcolorstyle+xml";
constexpr const char* kChartUserShapesContentType =
    "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml";

struct RelRecord {
    std::string id;
    std::string type;
    std::string target;
    std::string targetMode;
};

XmlElement LoadXmlRoot(const std::filesystem::path& packagePath, std::string_view entryPath)
{
    const std::string xmlText = Package::ReadEntryText(packagePath, entryPath);
    auto doc = XmlDocument::Load(StringToBytes(xmlText));
    EXPECT_FALSE(doc.IsNull()) << "Failed to parse XML entry: " << entryPath;
    return doc.GetRoot();
}

std::vector<std::uint8_t> ReadEntryBytes(const std::filesystem::path& packagePath, std::string_view entryPath)
{
    const auto archive = ZipArchive::FromZipBytes(ReadAllBytes(packagePath));
    const auto entry = archive.GetEntry(entryPath);
    EXPECT_FALSE(entry.IsNull()) << "Missing zip entry: " << entryPath;
    return entry.IsNull() ? std::vector<std::uint8_t>{} : entry.Open();
}

std::map<std::string, RelRecord> LoadRelsMap(const std::filesystem::path& packagePath, std::string_view relsPath)
{
    const auto root = LoadXmlRoot(packagePath, relsPath);
    std::map<std::string, RelRecord> rels;
    for (const auto& rel : root.GetElements(PkgRelNs + "Relationship")) {
        RelRecord rec;
        rec.id = rel.GetAttribute("Id").GetValue();
        rec.type = rel.GetAttribute("Type").GetValue();
        rec.target = rel.GetAttribute("Target").GetValue();
        const auto modeAttr = rel.GetAttribute("TargetMode");
        if (!modeAttr.IsNull()) {
            rec.targetMode = modeAttr.GetValue();
        }
        rels[rec.id] = std::move(rec);
    }
    return rels;
}

std::string ResolveRelativePartPath(std::string_view baseDir, std::string_view target)
{
    if (!target.empty() && target.front() == '/') {
        return std::string(target.substr(1));
    }

    std::vector<std::string> segments;
    auto pushSegments = [&segments](std::string_view path) {
        std::size_t pos = 0;
        while (pos < path.size()) {
            const std::size_t slash = path.find('/', pos);
            const std::size_t end = slash == std::string_view::npos ? path.size() : slash;
            const std::string_view seg = path.substr(pos, end - pos);
            if (seg == "..") {
                if (!segments.empty()) {
                    segments.pop_back();
                }
            } else if (!seg.empty() && seg != ".") {
                segments.emplace_back(seg);
            }
            pos = slash == std::string_view::npos ? path.size() : slash + 1;
        }
    };

    pushSegments(baseDir);
    pushSegments(target);

    std::string resolved;
    for (std::size_t i = 0; i < segments.size(); ++i) {
        if (i > 0) {
            resolved.push_back('/');
        }
        resolved += segments[i];
    }
    return resolved;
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

int CountDiagnosticCode(const LoadDiagnostics& diagnostics, std::string_view code)
{
    int count = 0;
    for (const auto& issue : diagnostics.GetIssues()) {
        if (issue.GetCode() == code) {
            ++count;
        }
    }
    return count;
}

// Minimal valid image byte fixtures with canonical format magic headers.
std::vector<std::uint8_t> MakePngBytes(std::uint8_t tag = 0x01)
{
    return {
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
        0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
        0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
        0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
        0xDE, tag, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45,
        0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82
    };
}

std::vector<std::uint8_t> MakeJpegBytes(std::uint8_t tag = 0x02)
{
    return {
        0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x10, 0x4A, 0x46,
        0x49, 0x46, 0x00, 0x01, 0x01, 0x00, 0x00, 0x01,
        0x00, 0x01, 0x00, 0x00, tag, 0xFF, 0xD9
    };
}

std::vector<std::uint8_t> MakeGifBytes(std::uint8_t tag = 0x03)
{
    return {
        0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 0x01, 0x00,
        0x01, 0x00, 0x80, 0x00, 0x00, 0xFF, 0xFF, 0xFF,
        0x00, 0x00, 0x00, 0x2C, 0x00, 0x00, 0x00, 0x00,
        0x01, 0x00, 0x01, 0x00, 0x00, 0x02, 0x02, 0x44,
        tag, 0x00, 0x3B
    };
}

std::vector<std::uint8_t> MakeBmpBytes(std::uint8_t tag = 0x04)
{
    return {
        0x42, 0x4D, 0x3A, 0x00, 0x00, 0x00, 0x00, 0x00,
        0x00, 0x00, 0x36, 0x00, 0x00, 0x00, 0x28, 0x00,
        0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x00,
        0x00, 0x00, 0x01, 0x00, 0x18, 0x00, 0x00, 0x00,
        0x00, 0x00, 0x04, 0x00, 0x00, 0x00, 0x00, 0x00,
        0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
        0x00, 0x00, 0x00, 0x00, 0x00, 0x00, tag, 0x20,
        0x40, 0x00
    };
}

std::string MinimalColumnChartXml(const std::string& title = "Column Chart")
{
    return "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
           "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" "
           "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
           "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
           "<c:chart>"
           "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>" + title + "</a:t></a:r></a:p></c:rich></c:tx></c:title>"
           "<c:plotArea><c:layout/>"
           "<c:barChart><c:barDir val=\"col\"/><c:grouping val=\"clustered\"/>"
           "<c:ser><c:idx val=\"0\"/><c:order val=\"0\"/>"
           "<c:val><c:numRef><c:f>Sheet1!$B$2:$B$4</c:f></c:numRef></c:val>"
           "</c:ser><c:axId val=\"1\"/><c:axId val=\"2\"/>"
           "</c:barChart>"
           "<c:catAx><c:axId val=\"1\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/></c:catAx>"
           "<c:valAx><c:axId val=\"2\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"l\"/><c:crossAx val=\"1\"/></c:valAx>"
           "</c:plotArea></c:chart></c:chartSpace>";
}

std::string MinimalChartExXml(const std::string& layoutId)
{
    return "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
           "<cx:chartSpace xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
           "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
           "xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\">"
           "<cx:chartData><cx:data id=\"0\">"
           "<cx:strDim type=\"cat\"><cx:f>Sheet1!$A$2:$A$4</cx:f></cx:strDim>"
           "<cx:numDim type=\"val\"><cx:f>Sheet1!$B$2:$B$4</cx:f></cx:numDim>"
           "</cx:data></cx:chartData>"
           "<cx:chart><cx:title pos=\"t\" align=\"ctr\" overlay=\"0\"/>"
           "<cx:plotArea><cx:plotAreaRegion>"
           "<cx:series layoutId=\"" + layoutId + "\" uniqueId=\"{11111111-1111-1111-1111-111111111111}\">"
           "<cx:dataId val=\"0\"/>"
           "</cx:series>"
           "</cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>";
}

std::map<std::string, std::string> BuildSingleSheetPackage(
    const std::string& sheetXml,
    const std::map<std::string, std::string>& extraEntries = {},
    const std::string& extraContentTypes = {})
{
    const std::string contentTypes =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
        "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
        "<Default Extension=\"png\" ContentType=\"image/png\"/>"
        "<Default Extension=\"jpeg\" ContentType=\"image/jpeg\"/>"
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

std::map<std::string, std::string> BuildTwoSheetPackage(
    const std::string& sheet1Xml,
    const std::string& sheet2Xml,
    const std::map<std::string, std::string>& extraEntries = {},
    const std::string& extraContentTypes = {})
{
    const std::string contentTypes =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
        "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
        "<Default Extension=\"png\" ContentType=\"image/png\"/>"
        "<Default Extension=\"jpeg\" ContentType=\"image/jpeg\"/>"
        "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
        "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
        "<Override PartName=\"/xl/worksheets/sheet2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
        + extraContentTypes
        + "</Types>";

    std::map<std::string, std::string> entries;
    entries["[Content_Types].xml"] = contentTypes;
    entries["_rels/.rels"] = kMinimalRootRels;
    entries["xl/workbook.xml"] =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
        "<sheets>"
        "<sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/>"
        "<sheet name=\"Sheet2\" sheetId=\"2\" r:id=\"rId2\"/>"
        "</sheets>"
        "</workbook>";
    entries["xl/_rels/workbook.xml.rels"] =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
        "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet2.xml\"/>"
        "</Relationships>";
    entries["xl/worksheets/sheet1.xml"] = sheet1Xml;
    entries["xl/worksheets/sheet2.xml"] = sheet2Xml;
    for (const auto& kv : extraEntries) {
        entries[kv.first] = kv.second;
    }
    return entries;
}

std::map<std::string, std::string> LoadContentTypeDefaults(const std::filesystem::path& packagePath)
{
    const auto ctRoot = LoadXmlRoot(packagePath, "[Content_Types].xml");
    std::map<std::string, std::string> defaults;
    for (const auto& def : ctRoot.GetElements(ContentTypeNs + "Default")) {
        defaults[def.GetAttribute("Extension").GetValue()] = def.GetAttribute("ContentType").GetValue();
    }
    return defaults;
}

std::map<std::string, std::string> LoadContentTypeOverrides(const std::filesystem::path& packagePath)
{
    const auto ctRoot = LoadXmlRoot(packagePath, "[Content_Types].xml");
    std::map<std::string, std::string> overrides;
    for (const auto& ov : ctRoot.GetElements(ContentTypeNs + "Override")) {
        overrides[ov.GetAttribute("PartName").GetValue()] = ov.GetAttribute("ContentType").GetValue();
    }
    return overrides;
}

}  // namespace

TEST(V267DrawingsAndChartsTests, PicturesCrudFormatsStreamUtf8PathValidationAndHandleLifetime)
{
    TempDir temp("v267-pictures-crud-formats");
    const auto outPath = temp.Path("pictures.xlsx");

    const auto pngBytes = MakePngBytes(0x11);
    const auto jpegBytes = MakeJpegBytes(0x22);
    const auto gifBytes = MakeGifBytes(0x33);
    const auto bmpBytes = MakeBmpBytes(0x44);
    const auto streamGifBytes = MakeGifBytes(0x55);
    const auto utf8JpgBytes = MakeJpegBytes(0x66);
    const auto replacementPngBytes = MakePngBytes(0x77);

    // Non-ASCII UTF-8 filename using explicit UTF-8 escapes so host codepage never alters bytes.
    const std::filesystem::path utf8ImagePath =
        temp.Root() / std::filesystem::u8path("\xE5\x9B\xBE\xE6\xA0\x87_logo.jpg");
    WriteAllBytes(utf8ImagePath, utf8JpgBytes);
    const std::string utf8ImagePathStr = utf8ImagePath.u8string();

    {
        Workbook workbook;
        auto& sheet = workbook.GetWorksheets()[0];
        auto& pictures = sheet.GetPictures();

        // 1. Add all 4 image formats via raw byte vectors.
        const int idxPng = pictures.Add(0, 0, 3, 2, pngBytes);
        const int idxJpeg = pictures.Add(4, 0, 7, 2, jpegBytes);
        const int idxGif = pictures.Add(8, 0, 11, 2, gifBytes);
        const int idxBmp = pictures.Add(12, 0, 15, 2, bmpBytes);
        ASSERT_EQ(0, idxPng);
        ASSERT_EQ(1, idxJpeg);
        ASSERT_EQ(2, idxGif);
        ASSERT_EQ(3, idxBmp);

        EXPECT_EQ(ImageType::Png, pictures[idxPng].GetImageType());
        EXPECT_EQ(ImageType::Jpeg, pictures[idxJpeg].GetImageType());
        EXPECT_EQ(ImageType::Gif, pictures[idxGif].GetImageType());
        EXPECT_EQ(ImageType::Bmp, pictures[idxBmp].GetImageType());
        EXPECT_EQ(pngBytes, pictures[idxPng].GetData());
        EXPECT_EQ(jpegBytes, pictures[idxJpeg].GetData());
        EXPECT_EQ(gifBytes, pictures[idxGif].GetData());
        EXPECT_EQ(bmpBytes, pictures[idxBmp].GetData());

        // 2. Add from binary std::istream (preserving embedded NUL bytes).
        const std::string streamPayload(
            reinterpret_cast<const char*>(streamGifBytes.data()),
            streamGifBytes.size());
        std::istringstream imageStream(streamPayload, std::ios::binary);
        const int idxStream = pictures.Add(0, 4, 3, 6, imageStream);
        ASSERT_EQ(4, idxStream);
        EXPECT_EQ(ImageType::Gif, pictures[idxStream].GetImageType());
        EXPECT_EQ(streamGifBytes, pictures[idxStream].GetData());

        // 3. Add from non-ASCII UTF-8 file path (.jpg normalized to ImageType::Jpeg).
        const int idxFile = pictures.Add(4, 4, 8, 7, std::string_view(utf8ImagePathStr));
        ASSERT_EQ(5, idxFile);
        EXPECT_EQ(ImageType::Jpeg, pictures[idxFile].GetImageType());
        EXPECT_EQ(utf8JpgBytes, pictures[idxFile].GetData());

        // 4. Property setters and SetData automatic ImageType update.
        auto mutablePic = pictures[idxPng];
        mutablePic.SetName("Hero Banner");
        mutablePic.SetUpperLeftRow(1);
        mutablePic.SetUpperLeftColumn(1);
        mutablePic.SetLowerRightRow(4);
        mutablePic.SetLowerRightColumn(3);
        EXPECT_EQ("Hero Banner", pictures[idxPng].GetName());
        EXPECT_EQ(1, pictures[idxPng].GetUpperLeftRow());
        EXPECT_EQ(1, pictures[idxPng].GetUpperLeftColumn());
        EXPECT_EQ(4, pictures[idxPng].GetLowerRightRow());
        EXPECT_EQ(3, pictures[idxPng].GetLowerRightColumn());

        // Add one temporary BMP picture and test SetData re-detection + empty rejection.
        const int idxSwap = pictures.Add(16, 0, 18, 2, bmpBytes);
        EXPECT_EQ(ImageType::Bmp, pictures[idxSwap].GetImageType());
        pictures[idxSwap].SetData(replacementPngBytes);
        EXPECT_EQ(ImageType::Png, pictures[idxSwap].GetImageType());
        EXPECT_EQ(replacementPngBytes, pictures[idxSwap].GetData());
        EXPECT_THROW(pictures[idxSwap].SetData(std::vector<std::uint8_t>{}), CellsException);
        pictures.RemoveAt(idxSwap);

        // 5. Validation checks.
        EXPECT_THROW(pictures.Add(-1, 0, 2, 2, pngBytes), CellsException);
        EXPECT_THROW(pictures.Add(0, -1, 2, 2, pngBytes), CellsException);
        EXPECT_THROW(pictures.Add(5, 0, 4, 2, pngBytes), CellsException);
        EXPECT_THROW(pictures.Add(0, 5, 2, 4, pngBytes), CellsException);
        EXPECT_THROW(pictures.Add(0, 0, 2, 2, std::vector<std::uint8_t>{}), CellsException);
        std::istringstream emptyStream("", std::ios::binary);
        EXPECT_THROW(pictures.Add(0, 0, 2, 2, emptyStream), CellsException);
        EXPECT_THROW(pictures.Add(0, 0, 2, 2, std::string_view("")), CellsException);
        EXPECT_THROW(pictures.Add(0, 0, 2, 2, std::string_view(temp.Path("missing_logo.png").u8string())), CellsException);
        EXPECT_THROW(pictures[idxPng].SetUpperLeftRow(-1), CellsException);
        EXPECT_THROW(pictures[idxPng].SetUpperLeftColumn(-1), CellsException);
        EXPECT_THROW(static_cast<void>(pictures[-1]), CellsException);
        EXPECT_THROW(static_cast<void>(pictures[99]), CellsException);
        EXPECT_THROW(pictures.RemoveAt(-1), CellsException);
        EXPECT_THROW(pictures.RemoveAt(99), CellsException);

        const Worksheet& constSheet = sheet;
        ASSERT_EQ(6, constSheet.GetPictures().GetCount());

        workbook.Save(outPath.string());
    }

    // Verify media parts exact bytes and [Content_Types].xml <Default> entries.
    {
        const auto defaults = LoadContentTypeDefaults(outPath);
        EXPECT_EQ("image/png", defaults.at("png"));
        EXPECT_EQ("image/jpeg", defaults.at("jpeg"));
        EXPECT_EQ("image/gif", defaults.at("gif"));
        EXPECT_EQ("image/bmp", defaults.at("bmp"));

        const auto drawingRels = LoadRelsMap(outPath, "xl/drawings/_rels/drawing1.xml.rels");
        ASSERT_EQ(6u, drawingRels.size());

        const std::vector<std::vector<std::uint8_t>> expectedPayloads = {
            pngBytes, jpegBytes, gifBytes, bmpBytes, streamGifBytes, utf8JpgBytes
        };
        for (std::size_t i = 0; i < expectedPayloads.size(); ++i) {
            const std::string rId = "rId" + std::to_string(i + 1);
            ASSERT_NE(drawingRels.end(), drawingRels.find(rId));
            EXPECT_EQ(kImageRelType, drawingRels.at(rId).type);
            const std::string mediaPath = ResolveRelativePartPath("xl/drawings", drawingRels.at(rId).target);
            EXPECT_TRUE(Contains(mediaPath, "xl/media/image" + std::to_string(i + 1) + "."));
            EXPECT_EQ(expectedPayloads[i], ReadEntryBytes(outPath, mediaPath));
        }
    }

    // Reload and verify round-trip fidelity.
    {
        Workbook loaded(outPath.string());
        const auto& pictures = loaded.GetWorksheets()[0].GetPictures();
        ASSERT_EQ(6, pictures.GetCount());

        EXPECT_EQ("Hero Banner", pictures[0].GetName());
        EXPECT_EQ(1, pictures[0].GetUpperLeftRow());
        EXPECT_EQ(1, pictures[0].GetUpperLeftColumn());
        EXPECT_EQ(4, pictures[0].GetLowerRightRow());
        EXPECT_EQ(3, pictures[0].GetLowerRightColumn());
        EXPECT_EQ(ImageType::Png, pictures[0].GetImageType());
        EXPECT_EQ(pngBytes, pictures[0].GetData());

        EXPECT_EQ(ImageType::Jpeg, pictures[1].GetImageType());
        EXPECT_EQ(jpegBytes, pictures[1].GetData());

        EXPECT_EQ(ImageType::Gif, pictures[2].GetImageType());
        EXPECT_EQ(gifBytes, pictures[2].GetData());

        EXPECT_EQ(ImageType::Bmp, pictures[3].GetImageType());
        EXPECT_EQ(bmpBytes, pictures[3].GetData());

        EXPECT_EQ(ImageType::Gif, pictures[4].GetImageType());
        EXPECT_EQ(streamGifBytes, pictures[4].GetData());

        EXPECT_EQ(ImageType::Jpeg, pictures[5].GetImageType());
        EXPECT_EQ(utf8JpgBytes, pictures[5].GetData());
    }

    // Handle lifetime stability across 20 Add reallocations and RemoveAt(0).
    {
        Workbook wb;
        auto& pictures = wb.GetWorksheets()[0].GetPictures();

        pictures.Add(0, 0, 1, 1, pngBytes);
        pictures.Add(2, 0, 3, 1, jpegBytes);

        Picture h0 = pictures[0];
        Picture h1 = pictures[1];
        h0.SetName("Pic0");
        h1.SetName("Pic1");

        for (int i = 0; i < 20; ++i) {
            pictures.Add(4 + i, 0, 5 + i, 1, gifBytes);
        }
        ASSERT_EQ(22, pictures.GetCount());

        h1.SetName("SurvivedRealloc");
        EXPECT_EQ("SurvivedRealloc", pictures[1].GetName());

        pictures.RemoveAt(0);
        ASSERT_EQ(21, pictures.GetCount());

        // Detached h0 mutation must be memory-safe and not affect new index 0 (h1).
        h0.SetName("DetachedPic");
        EXPECT_EQ("SurvivedRealloc", pictures[0].GetName());
        EXPECT_EQ("SurvivedRealloc", h1.GetName());

        pictures.Clear();
        EXPECT_EQ(0, pictures.GetCount());
    }
}

TEST(V267DrawingsAndChartsTests, ShapesCrudAutoShapeGeometryMappingConnectorsAndHandleLifetime)
{
    TempDir temp("v267-shapes-crud-mapping");
    const auto outPath = temp.Path("shapes.xlsx");

    struct ShapeSpec {
        AutoShapeType type;
        const char* expectedGeometry;
        AutoShapeType expectedRoundTripType;
    };

    const std::vector<ShapeSpec> specs = {
        {AutoShapeType::Rectangle, "rect", AutoShapeType::Rectangle},
        {AutoShapeType::RoundedRectangle, "roundRect", AutoShapeType::RoundedRectangle},
        {AutoShapeType::Ellipse, "ellipse", AutoShapeType::Ellipse},
        {AutoShapeType::Star12Point, "star12", AutoShapeType::Star12Point},
        {AutoShapeType::RightArrow, "rightArrow", AutoShapeType::RightArrow},
        {AutoShapeType::StraightConnector, "straightConnector1", AutoShapeType::StraightConnector},
        {AutoShapeType::BentConnector, "bentConnector3", AutoShapeType::BentConnector},
        {AutoShapeType::CurvedConnector, "curvedConnector3", AutoShapeType::CurvedConnector},
    };

    {
        Workbook workbook;
        auto& sheet = workbook.GetWorksheets()[0];
        auto& shapes = sheet.GetShapes();

        for (std::size_t i = 0; i < specs.size(); ++i) {
            const int row = static_cast<int>(i) * 3;
            const int idx = shapes.Add(row, 0, row + 2, 3, specs[i].type);
            ASSERT_EQ(static_cast<int>(i), idx);
            auto shape = shapes[idx];
            EXPECT_EQ(specs[i].expectedGeometry, shape.GetGeometryType());
            EXPECT_EQ(specs[i].expectedRoundTripType, shape.GetAutoShapeType());
            shape.SetName("ShapePreset_" + std::to_string(i));
        }

        // Custom preset geometry maps to AutoShapeType::Unknown; empty string resets to "rect".
        const int customIdx = shapes.Add(0, 5, 2, 7, AutoShapeType::Diamond);
        auto customShape = shapes[customIdx];
        customShape.SetName("CustomPresetShape");
        customShape.SetGeometryType("customPreset");
        EXPECT_EQ("customPreset", customShape.GetGeometryType());
        EXPECT_EQ(AutoShapeType::Unknown, customShape.GetAutoShapeType());

        const int resetIdx = shapes.Add(3, 5, 5, 7, AutoShapeType::Heart);
        auto resetShape = shapes[resetIdx];
        resetShape.SetName("ResetToRectShape");
        resetShape.SetGeometryType("");
        EXPECT_EQ("rect", resetShape.GetGeometryType());
        EXPECT_EQ(AutoShapeType::Rectangle, resetShape.GetAutoShapeType());

        // SetAutoShapeType updates GeometryType bidirectionally.
        resetShape.SetAutoShapeType(AutoShapeType::Star5Point);
        EXPECT_EQ("star5", resetShape.GetGeometryType());
        EXPECT_EQ(AutoShapeType::Star5Point, resetShape.GetAutoShapeType());

        // Alternate connector geometry strings map back to BentConnector / CurvedConnector.
        const int altConnIdx = shapes.Add(6, 5, 8, 7, AutoShapeType::Rectangle);
        auto altConn = shapes[altConnIdx];
        altConn.SetGeometryType("bentConnector2");
        EXPECT_EQ(AutoShapeType::BentConnector, altConn.GetAutoShapeType());
        altConn.SetGeometryType("curvedConnector4");
        EXPECT_EQ(AutoShapeType::CurvedConnector, altConn.GetAutoShapeType());
        shapes.RemoveAt(altConnIdx);

        // Anchor getters/setters and validation.
        auto first = shapes[0];
        first.SetUpperLeftRow(1);
        first.SetUpperLeftColumn(1);
        first.SetLowerRightRow(3);
        first.SetLowerRightColumn(4);
        EXPECT_EQ(1, shapes[0].GetUpperLeftRow());
        EXPECT_EQ(1, shapes[0].GetUpperLeftColumn());
        EXPECT_EQ(3, shapes[0].GetLowerRightRow());
        EXPECT_EQ(4, shapes[0].GetLowerRightColumn());

        EXPECT_THROW(shapes.Add(-1, 0, 2, 2, AutoShapeType::Rectangle), CellsException);
        EXPECT_THROW(shapes.Add(0, -1, 2, 2, AutoShapeType::Rectangle), CellsException);
        EXPECT_THROW(shapes.Add(5, 0, 4, 2, AutoShapeType::Rectangle), CellsException);
        EXPECT_THROW(shapes.Add(0, 5, 2, 4, AutoShapeType::Rectangle), CellsException);
        EXPECT_THROW(first.SetUpperLeftRow(-1), CellsException);
        EXPECT_THROW(first.SetUpperLeftColumn(-1), CellsException);
        EXPECT_THROW(static_cast<void>(shapes[-1]), CellsException);
        EXPECT_THROW(static_cast<void>(shapes[99]), CellsException);
        EXPECT_THROW(shapes.RemoveAt(-1), CellsException);
        EXPECT_THROW(shapes.RemoveAt(99), CellsException);

        const Worksheet& constSheet = sheet;
        ASSERT_EQ(static_cast<int>(specs.size()) + 2, constSheet.GetShapes().GetCount());

        workbook.Save(outPath.string());
    }

    // Verify drawing part and reload round-trip.
    {
        EXPECT_TRUE(Package::EntryExists(outPath, "xl/drawings/drawing1.xml"));
        const auto overrides = LoadContentTypeOverrides(outPath);
        EXPECT_EQ(kDrawingContentType, overrides.at("/xl/drawings/drawing1.xml"));

        Workbook loaded(outPath.string());
        const auto& shapes = loaded.GetWorksheets()[0].GetShapes();
        ASSERT_EQ(static_cast<int>(specs.size()) + 2, shapes.GetCount());

        EXPECT_EQ(1, shapes[0].GetUpperLeftRow());
        EXPECT_EQ(1, shapes[0].GetUpperLeftColumn());
        EXPECT_EQ(3, shapes[0].GetLowerRightRow());
        EXPECT_EQ(4, shapes[0].GetLowerRightColumn());

        for (std::size_t i = 0; i < specs.size(); ++i) {
            const auto shape = shapes[static_cast<int>(i)];
            EXPECT_EQ("ShapePreset_" + std::to_string(i), shape.GetName());
            EXPECT_EQ(specs[i].expectedGeometry, shape.GetGeometryType());
            EXPECT_EQ(specs[i].expectedRoundTripType, shape.GetAutoShapeType());
        }

        const auto loadedCustom = shapes[static_cast<int>(specs.size())];
        EXPECT_EQ("CustomPresetShape", loadedCustom.GetName());
        EXPECT_EQ("customPreset", loadedCustom.GetGeometryType());
        EXPECT_EQ(AutoShapeType::Unknown, loadedCustom.GetAutoShapeType());

        const auto loadedReset = shapes[static_cast<int>(specs.size()) + 1];
        EXPECT_EQ("ResetToRectShape", loadedReset.GetName());
        EXPECT_EQ("star5", loadedReset.GetGeometryType());
        EXPECT_EQ(AutoShapeType::Star5Point, loadedReset.GetAutoShapeType());
    }

    // Handle lifetime stability across 20 Add reallocations and RemoveAt(0).
    {
        Workbook wb;
        auto& shapes = wb.GetWorksheets()[0].GetShapes();

        shapes.Add(0, 0, 1, 1, AutoShapeType::Rectangle);
        shapes.Add(2, 0, 3, 1, AutoShapeType::Ellipse);

        Shape h0 = shapes[0];
        Shape h1 = shapes[1];
        h0.SetName("Shape0");
        h1.SetName("Shape1");

        for (int i = 0; i < 20; ++i) {
            shapes.Add(4 + i, 0, 5 + i, 1, AutoShapeType::Diamond);
        }
        ASSERT_EQ(22, shapes.GetCount());

        h1.SetName("SurvivedShapeRealloc");
        h1.SetAutoShapeType(AutoShapeType::Hexagon);
        EXPECT_EQ("SurvivedShapeRealloc", shapes[1].GetName());
        EXPECT_EQ(AutoShapeType::Hexagon, shapes[1].GetAutoShapeType());

        shapes.RemoveAt(0);
        ASSERT_EQ(21, shapes.GetCount());

        h0.SetName("DetachedShape");
        EXPECT_EQ("SurvivedShapeRealloc", shapes[0].GetName());
        EXPECT_EQ("SurvivedShapeRealloc", h1.GetName());

        shapes.Clear();
        EXPECT_EQ(0, shapes.GetCount());
    }
}

TEST(V267DrawingsAndChartsTests, ChartsAll18ProgrammaticTypesAmpersandSheetEscapingAndChartExRejection)
{
    TempDir temp("v267-charts-18types-escaping");
    const auto outPath = temp.Path("charts18.xlsx");

    const std::array<ChartType, 18> programmaticTypes = {
        ChartType::Bar,
        ChartType::Column,
        ChartType::Line,
        ChartType::Area,
        ChartType::Pie,
        ChartType::Doughnut,
        ChartType::Scatter,
        ChartType::Bubble,
        ChartType::Radar,
        ChartType::Stock,
        ChartType::Bar3D,
        ChartType::Column3D,
        ChartType::Line3D,
        ChartType::Area3D,
        ChartType::Pie3D,
        ChartType::Surface3D,
        ChartType::SurfaceWireframe3D,
        ChartType::Contour,
    };

    const std::array<ChartType, 8> unsupportedTypes = {
        ChartType::Waterfall,
        ChartType::Treemap,
        ChartType::Sunburst,
        ChartType::Histogram,
        ChartType::BoxAndWhisker,
        ChartType::Funnel,
        ChartType::Map,
        ChartType::Unknown,
    };

    const std::string dataRange = "'R&D'!$B$1:$B$5";

    {
        Workbook workbook;
        auto& sheet = workbook.GetWorksheets()[0];
        sheet.SetName("R&D");

        auto& cells = sheet.GetCells();
        cells["A1"].PutValue("Quarter");
        cells["B1"].PutValue("Spend");
        for (int row = 1; row <= 4; ++row) {
            cells(row, 0).PutValue("Q" + std::to_string(row));
            cells(row, 1).PutValue(100.0 * row);
        }

        auto& charts = sheet.GetCharts();

        // Unsupported ChartEx & Unknown types must throw UnsupportedFeatureException.
        for (const ChartType unsupported : unsupportedTypes) {
            EXPECT_THROW(
                charts.Add(unsupported, dataRange, 0, 0, 10, 5),
                UnsupportedFeatureException);
        }
        EXPECT_EQ(0, charts.GetCount());

        // Add all 18 programmatic chart types referencing a sheet name containing '&'.
        for (std::size_t i = 0; i < programmaticTypes.size(); ++i) {
            const int baseRow = static_cast<int>(i) * 12;
            const int idx = charts.Add(programmaticTypes[i], dataRange, baseRow, 3, baseRow + 10, 9);
            ASSERT_EQ(static_cast<int>(i), idx);
            EXPECT_EQ(programmaticTypes[i], charts[idx].GetChartType());
            EXPECT_EQ(baseRow, charts[idx].GetUpperLeftRow());
            EXPECT_EQ(3, charts[idx].GetUpperLeftColumn());
            EXPECT_EQ(baseRow + 10, charts[idx].GetLowerRightRow());
            EXPECT_EQ(9, charts[idx].GetLowerRightColumn());
        }

        EXPECT_THROW(static_cast<void>(charts[-1]), CellsException);
        EXPECT_THROW(static_cast<void>(charts[99]), CellsException);
        EXPECT_THROW(charts.RemoveAt(-1), CellsException);
        EXPECT_THROW(charts.RemoveAt(99), CellsException);

        const Worksheet& constSheet = sheet;
        ASSERT_EQ(18, constSheet.GetCharts().GetCount());

        workbook.Save(outPath.string());
    }

    // Every xl/charts/chart{1..18}.xml must parse cleanly (verifying '&' -> '&amp;' in all 5 <c:f> sites).
    for (int i = 1; i <= 18; ++i) {
        const std::string chartEntry = "xl/charts/chart" + std::to_string(i) + ".xml";
        ASSERT_TRUE(Package::EntryExists(outPath, chartEntry)) << chartEntry;
        const std::string rawXml = Package::ReadEntryText(outPath, chartEntry);
        EXPECT_TRUE(Contains(rawXml, "'R&amp;D'!$B$1:$B$5")) << chartEntry;

        const auto doc = XmlDocument::Load(StringToBytes(rawXml));
        ASSERT_FALSE(doc.IsNull()) << "Malformed XML in " << chartEntry;

        int formulaCount = 0;
        for (const auto& elem : doc.GetRoot().GetDescendantsAndSelf()) {
            if (elem.GetName() == ChartNs + "f") {
                EXPECT_EQ(dataRange, elem.GetValue()) << chartEntry;
                ++formulaCount;
            }
        }
        EXPECT_GE(formulaCount, 1) << chartEntry;
    }

    // Reload and assert all 18 ChartTypes round-trip accurately.
    {
        Workbook loaded(outPath.string());
        const auto& charts = loaded.GetWorksheets()[0].GetCharts();
        ASSERT_EQ(18, charts.GetCount());
        for (std::size_t i = 0; i < programmaticTypes.size(); ++i) {
            const auto chart = charts[static_cast<int>(i)];
            EXPECT_EQ(programmaticTypes[i], chart.GetChartType()) << "Chart index " << i;
            EXPECT_FALSE(chart.GetName().empty());
            EXPECT_EQ(static_cast<int>(i) * 12, chart.GetUpperLeftRow());
            EXPECT_EQ(3, chart.GetUpperLeftColumn());
            EXPECT_EQ(static_cast<int>(i) * 12 + 10, chart.GetLowerRightRow());
            EXPECT_EQ(9, chart.GetLowerRightColumn());
        }
    }

    // ChartCollection RemoveAt, Clear, and handle lifetime stability across 20 Add calls.
    {
        Workbook wb;
        auto& charts = wb.GetWorksheets()[0].GetCharts();
        charts.Add(ChartType::Bar, "Sheet1!$A$1:$A$3", 0, 0, 5, 5);
        charts.Add(ChartType::Pie, "Sheet1!$A$1:$A$3", 6, 0, 11, 5);
        Chart h1 = charts[1];
        for (int i = 0; i < 20; ++i) {
            charts.Add(ChartType::Line, "Sheet1!$A$1:$A$3", 12 + i, 0, 15 + i, 5);
        }
        ASSERT_EQ(22, charts.GetCount());
        charts.RemoveAt(0);
        ASSERT_EQ(21, charts.GetCount());
        EXPECT_EQ(ChartType::Pie, h1.GetChartType());
        EXPECT_EQ(ChartType::Pie, charts[0].GetChartType());
        charts.Clear();
        EXPECT_EQ(0, charts.GetCount());
    }
}

TEST(V267DrawingsAndChartsTests, ShapeOnlyExternalHyperlinkPreservesDrawingRelsAndDoesNotCorruptRIdAttributes)
{
    TempDir temp("v267-shape-only-hyperlink-rels");
    const auto inPath = temp.Path("shape-link-in.xlsx");
    const auto outShapeOnlyPath = temp.Path("shape-link-only-out.xlsx");
    const auto outWithPicPath = temp.Path("shape-link-plus-pic-out.xlsx");

    const std::string sheetXml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
        "<sheetData><row r=\"1\"><c r=\"A1\"><v>42</v></c></row></sheetData>"
        "<drawing r:id=\"rId1\"/>"
        "</worksheet>";

    const std::string sheetRels =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"/>"
        "</Relationships>";

    // Shape-only drawing with name="rId1" and descr="rId1" alongside <a:hlinkClick r:id="rId1"/>.
    const std::string drawingXml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
        "<xdr:twoCellAnchor>"
        "<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
        "<xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
        "<xdr:sp macro=\"\" textlink=\"\">"
        "<xdr:nvSpPr>"
        "<xdr:cNvPr id=\"7\" name=\"rId1\" descr=\"rId1\">"
        "<a:hlinkClick r:id=\"rId1\"/>"
        "</xdr:cNvPr>"
        "<xdr:cNvSpPr/>"
        "</xdr:nvSpPr>"
        "<xdr:spPr>"
        "<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"914400\" cy=\"457200\"/></a:xfrm>"
        "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>"
        "</xdr:spPr>"
        "</xdr:sp>"
        "<xdr:clientData/>"
        "</xdr:twoCellAnchor>"
        "</xdr:wsDr>";

    const std::string drawingRels =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"https://example.com/shape-link\" TargetMode=\"External\"/>"
        "</Relationships>";

    Package::CreatePackage(
        inPath,
        BuildSingleSheetPackage(
            sheetXml,
            {
                {"xl/worksheets/_rels/sheet1.xml.rels", sheetRels},
                {"xl/drawings/drawing1.xml", drawingXml},
                {"xl/drawings/_rels/drawing1.xml.rels", drawingRels},
            },
            "<Override PartName=\"/xl/drawings/drawing1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>"));

    // Part 1: Re-save with ZERO pictures and ZERO charts -> drawing1.xml.rels MUST still be emitted.
    {
        Workbook loaded(inPath.string());
        auto& sheet = loaded.GetWorksheets()[0];
        EXPECT_EQ(0, sheet.GetPictures().GetCount());
        EXPECT_EQ(0, sheet.GetCharts().GetCount());
        ASSERT_EQ(1, sheet.GetShapes().GetCount());
        EXPECT_EQ("rId1", sheet.GetShapes()[0].GetName());

        loaded.Save(outShapeOnlyPath.string());

        ASSERT_TRUE(Package::EntryExists(outShapeOnlyPath, "xl/drawings/_rels/drawing1.xml.rels"))
            << "Shape-only external hyperlink must preserve xl/drawings/_rels/drawing1.xml.rels.";

        const auto savedRels = LoadRelsMap(outShapeOnlyPath, "xl/drawings/_rels/drawing1.xml.rels");
        ASSERT_EQ(1u, savedRels.size());

        const auto savedDrawing = LoadXmlRoot(outShapeOnlyPath, "xl/drawings/drawing1.xml");
        bool foundHlink = false;
        for (const auto& elem : savedDrawing.GetDescendantsAndSelf()) {
            if (elem.GetName() == XdrNs + "cNvPr" && elem.GetAttribute("id").GetValue() == "7") {
                EXPECT_EQ("rId1", elem.GetAttribute("name").GetValue());
                EXPECT_EQ("rId1", elem.GetAttribute("descr").GetValue());
                const auto hlink = elem.GetElement(DrawingMainNs + "hlinkClick");
                ASSERT_FALSE(hlink.IsNull());
                const std::string relId = hlink.GetAttribute(RelNs + "id").GetValue();
                ASSERT_NE(savedRels.end(), savedRels.find(relId));
                EXPECT_EQ(kHyperlinkRelType, savedRels.at(relId).type);
                EXPECT_EQ("https://example.com/shape-link", savedRels.at(relId).target);
                EXPECT_EQ("External", savedRels.at(relId).targetMode);
                foundHlink = true;
            }
        }
        EXPECT_TRUE(foundHlink);
    }

    // Part 2: Add a picture before saving -> picture claims rId1, hyperlink shifts to rId2,
    // while <xdr:cNvPr name="rId1" descr="rId1"> MUST remain uncorrupted!
    {
        Workbook loaded(inPath.string());
        auto& sheet = loaded.GetWorksheets()[0];
        sheet.GetPictures().Add(6, 0, 10, 3, MakePngBytes(0x88));

        loaded.Save(outWithPicPath.string());

        ASSERT_TRUE(Package::EntryExists(outWithPicPath, "xl/drawings/_rels/drawing1.xml.rels"));
        const auto savedRels = LoadRelsMap(outWithPicPath, "xl/drawings/_rels/drawing1.xml.rels");
        ASSERT_EQ(2u, savedRels.size());
        EXPECT_EQ(kImageRelType, savedRels.at("rId1").type);
        EXPECT_EQ(kHyperlinkRelType, savedRels.at("rId2").type);
        EXPECT_EQ("https://example.com/shape-link", savedRels.at("rId2").target);
        EXPECT_EQ("External", savedRels.at("rId2").targetMode);

        const auto savedDrawing = LoadXmlRoot(outWithPicPath, "xl/drawings/drawing1.xml");
        bool verifiedShape = false;
        for (const auto& elem : savedDrawing.GetDescendantsAndSelf()) {
            if (elem.GetName() == XdrNs + "cNvPr" && elem.GetAttribute("id").GetValue() == "7") {
                EXPECT_EQ("rId1", elem.GetAttribute("name").GetValue())
                    << "Structured rId remapping must not corrupt non-relationship name attribute.";
                EXPECT_EQ("rId1", elem.GetAttribute("descr").GetValue())
                    << "Structured rId remapping must not corrupt non-relationship descr attribute.";
                const auto hlink = elem.GetElement(DrawingMainNs + "hlinkClick");
                ASSERT_FALSE(hlink.IsNull());
                EXPECT_EQ("rId2", hlink.GetAttribute(RelNs + "id").GetValue());
                verifiedShape = true;
            }
        }
        EXPECT_TRUE(verifiedShape);

        Workbook reloaded(outWithPicPath.string());
        EXPECT_EQ(1, reloaded.GetWorksheets()[0].GetPictures().GetCount());
        ASSERT_EQ(1, reloaded.GetWorksheets()[0].GetShapes().GetCount());
        EXPECT_EQ("rId1", reloaded.GetWorksheets()[0].GetShapes()[0].GetName());
    }
}

TEST(V267DrawingsAndChartsTests, GroupShapeEmbeddedImageAndChartRIdSwapCreationIdAndOneCellAnchorClamping)
{
    TempDir temp("v267-group-rid-swap-emu-clamp");
    const auto inPath = temp.Path("group-and-clamp-in.xlsx");
    const auto outPath = temp.Path("group-and-clamp-out.xlsx");

    const auto groupPngBytes = MakePngBytes(0xA1);
    const auto topJpegBytes = MakeJpegBytes(0xB2);

    const std::string sheet1Xml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
        "<sheetData><row r=\"1\"><c r=\"A1\"><v>10</v></c><c r=\"B1\"><v>20</v></c></row></sheetData>"
        "<drawing r:id=\"rId1\"/>"
        "</worksheet>";

    const std::string sheet2Xml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
        "<sheetData><row r=\"1\"><c r=\"A1\"><v>30</v></c></row></sheetData>"
        "<drawing r:id=\"rId1\"/>"
        "</worksheet>";

    const std::string sheet1Rels =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"/>"
        "</Relationships>";

    const std::string sheet2Rels =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing2.xml\"/>"
        "</Relationships>";

    // Sheet1 drawing: <xdr:grpSp> with embedded chart (rId1) and embedded image (rId2).
    // On save, ShapeImages claims rId1 and PreservedCharts claims rId2 -> exact rId1 <-> rId2 swap!
    // Also includes an unbraced lowercase <a14:creationId> GUID and name="rId1" guard.
    const std::string drawing1Xml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
        "xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">"
        "<xdr:twoCellAnchor>"
        "<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
        "<xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
        "<xdr:grpSp>"
        "<xdr:nvGrpSpPr><xdr:cNvPr id=\"10\" name=\"rId1\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>"
        "<xdr:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"3000000\" cy=\"2000000\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"3000000\" cy=\"2000000\"/></a:xfrm></xdr:grpSpPr>"
        "<xdr:pic>"
        "<xdr:nvPicPr><xdr:cNvPr id=\"11\" name=\"EmbeddedPic\"/><xdr:cNvPicPr/></xdr:nvPicPr>"
        "<xdr:blipFill><a:blip r:embed=\"rId2\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>"
        "<xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1000000\" cy=\"1000000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr>"
        "</xdr:pic>"
        "<xdr:graphicFrame macro=\"\">"
        "<xdr:nvGraphicFramePr><xdr:cNvPr id=\"12\" name=\"EmbeddedChart\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>"
        "<xdr:xfrm><a:off x=\"1000000\" y=\"0\"/><a:ext cx=\"2000000\" cy=\"2000000\"/></xdr:xfrm>"
        "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">"
        "<c:chart r:id=\"rId1\"/>"
        "</a:graphicData></a:graphic>"
        "</xdr:graphicFrame>"
        "<xdr:sp macro=\"\" textlink=\"\">"
        "<xdr:nvSpPr>"
        "<xdr:cNvPr id=\"13\" name=\"CreationIdShape\">"
        "<a:extLst><a:ext uri=\"{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}\">"
        "<a14:creationId xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2014/main\" id=\"a1b2c3d4-e5f6-7890-abcd-ef1234567890\"/>"
        "</a:ext></a:extLst>"
        "</xdr:cNvPr>"
        "<xdr:cNvSpPr/>"
        "</xdr:nvSpPr>"
        "<xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"500000\" cy=\"500000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr>"
        "</xdr:sp>"
        "</xdr:grpSp>"
        "<xdr:clientData/>"
        "</xdr:twoCellAnchor>"
        "</xdr:wsDr>";

    const std::string drawing1Rels =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart1.xml\"/>"
        "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image1.png\"/>"
        "</Relationships>";

    // Sheet2 drawing: extreme oneCellAnchor EMU values testing 64-bit clamping without UB,
    // plus a oneCellAnchor chart testing GetExtentCx / GetExtentCy.
    const std::string drawing2Xml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
        "xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">"
        "<xdr:oneCellAnchor>"
        "<xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
        "<xdr:ext cx=\"999999999999999999\" cy=\"999999999999999999\"/>"
        "<xdr:pic>"
        "<xdr:nvPicPr><xdr:cNvPr id=\"21\" name=\"HugeOneCellPic\"/><xdr:cNvPicPr/></xdr:nvPicPr>"
        "<xdr:blipFill><a:blip r:embed=\"rId1\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>"
        "<xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"999999999999999999\" cy=\"999999999999999999\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr>"
        "</xdr:pic>"
        "<xdr:clientData/>"
        "</xdr:oneCellAnchor>"
        "<xdr:oneCellAnchor>"
        "<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
        "<xdr:ext cx=\"999999999999999999\" cy=\"999999999999999999\"/>"
        "<xdr:sp macro=\"\" textlink=\"\">"
        "<xdr:nvSpPr><xdr:cNvPr id=\"22\" name=\"HugeOneCellShape\"/><xdr:cNvSpPr/></xdr:nvSpPr>"
        "<xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"500000\" cy=\"500000\"/></a:xfrm><a:prstGeom prst=\"ellipse\"><a:avLst/></a:prstGeom></xdr:spPr>"
        "</xdr:sp>"
        "<xdr:clientData/>"
        "</xdr:oneCellAnchor>"
        "<xdr:oneCellAnchor>"
        "<xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
        "<xdr:ext cx=\"3048000\" cy=\"1905000\"/>"
        "<xdr:graphicFrame macro=\"\">"
        "<xdr:nvGraphicFramePr><xdr:cNvPr id=\"23\" name=\"OneCellChart\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>"
        "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>"
        "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">"
        "<c:chart r:id=\"rId2\"/>"
        "</a:graphicData></a:graphic>"
        "</xdr:graphicFrame>"
        "<xdr:clientData/>"
        "</xdr:oneCellAnchor>"
        "</xdr:wsDr>";

    const std::string drawing2Rels =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image2.jpeg\"/>"
        "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart2.xml\"/>"
        "</Relationships>";

    Package::CreatePackage(
        inPath,
        BuildTwoSheetPackage(
            sheet1Xml,
            sheet2Xml,
            {
                {"xl/worksheets/_rels/sheet1.xml.rels", sheet1Rels},
                {"xl/worksheets/_rels/sheet2.xml.rels", sheet2Rels},
                {"xl/drawings/drawing1.xml", drawing1Xml},
                {"xl/drawings/_rels/drawing1.xml.rels", drawing1Rels},
                {"xl/drawings/drawing2.xml", drawing2Xml},
                {"xl/drawings/_rels/drawing2.xml.rels", drawing2Rels},
                {"xl/media/image1.png", BytesToString(groupPngBytes)},
                {"xl/media/image2.jpeg", BytesToString(topJpegBytes)},
                {"xl/charts/chart1.xml", MinimalColumnChartXml("Group Embedded Chart")},
                {"xl/charts/chart2.xml", MinimalColumnChartXml("OneCell Chart")},
            },
            "<Override PartName=\"/xl/drawings/drawing1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>"
            "<Override PartName=\"/xl/drawings/drawing2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>"
            "<Override PartName=\"/xl/charts/chart1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chart+xml\"/>"
            "<Override PartName=\"/xl/charts/chart2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chart+xml\"/>"));

    // Load and verify model state before saving.
    {
        Workbook loaded(inPath.string());
        auto& s1 = loaded.GetWorksheets()[0];
        EXPECT_EQ(1, s1.GetShapes().GetCount());
        EXPECT_EQ(0, s1.GetPictures().GetCount());
        EXPECT_EQ(0, s1.GetCharts().GetCount());

        auto& s2 = loaded.GetWorksheets()[1];
        ASSERT_EQ(1, s2.GetPictures().GetCount());
        const auto hugePic = s2.GetPictures()[0];
        EXPECT_EQ(3, hugePic.GetUpperLeftRow());
        EXPECT_EQ(2, hugePic.GetUpperLeftColumn());
        EXPECT_GE(hugePic.GetLowerRightRow(), hugePic.GetUpperLeftRow());
        EXPECT_LE(hugePic.GetLowerRightRow(), 1048575);
        EXPECT_GE(hugePic.GetLowerRightColumn(), hugePic.GetUpperLeftColumn());
        EXPECT_LE(hugePic.GetLowerRightColumn(), 16383);
        EXPECT_EQ(topJpegBytes, hugePic.GetData());

        ASSERT_EQ(1, s2.GetShapes().GetCount());
        const auto hugeShape = s2.GetShapes()[0];
        EXPECT_GE(hugeShape.GetLowerRightRow(), hugeShape.GetUpperLeftRow());
        EXPECT_LE(hugeShape.GetLowerRightRow(), 1048575);
        EXPECT_GE(hugeShape.GetLowerRightColumn(), hugeShape.GetUpperLeftColumn());
        EXPECT_LE(hugeShape.GetLowerRightColumn(), 16383);

        ASSERT_EQ(1, s2.GetCharts().GetCount());
        const auto oneCellChart = s2.GetCharts()[0];
        EXPECT_EQ(ChartType::Column, oneCellChart.GetChartType());
        EXPECT_EQ(3048000, oneCellChart.GetExtentCx());
        EXPECT_EQ(1905000, oneCellChart.GetExtentCy());

        loaded.Save(outPath.string());
    }

    // Verify Sheet1 saved drawing1.xml and drawing1.xml.rels:
    // - No duplicate top-level chart anchors (only 1 twoCellAnchor containing the grpSp)
    // - Exact rId1 <-> rId2 swap resolved cleanly (blip -> image rId1, chart -> chart rId2)
    // - name="rId1" on <xdr:cNvPr> was NOT corrupted
    // - <a14:creationId> GUID normalized to braced uppercase
    {
        const auto d1Root = LoadXmlRoot(outPath, "xl/drawings/drawing1.xml");
        const auto anchors = d1Root.GetElements(XdrNs + "twoCellAnchor");
        ASSERT_EQ(1u, anchors.size()) << "Preserved group chart must not produce a duplicate top-level anchor.";

        const auto d1Rels = LoadRelsMap(outPath, "xl/drawings/_rels/drawing1.xml.rels");
        ASSERT_EQ(2u, d1Rels.size());

        std::string blipRId;
        std::string chartRId;
        std::string grpName;
        std::string creationIdValue;

        for (const auto& elem : d1Root.GetDescendantsAndSelf()) {
            if (elem.GetName() == XdrNs + "cNvPr" && elem.GetAttribute("id").GetValue() == "10") {
                grpName = elem.GetAttribute("name").GetValue();
            } else if (elem.GetName() == DrawingMainNs + "blip") {
                blipRId = elem.GetAttribute(RelNs + "embed").GetValue();
            } else if (elem.GetName() == ChartNs + "chart") {
                chartRId = elem.GetAttribute(RelNs + "id").GetValue();
            } else if (elem.GetName() == A14Ns + "creationId") {
                creationIdValue = elem.GetAttribute("id").GetValue();
            }
        }

        EXPECT_EQ("rId1", grpName) << "rId1 <-> rId2 swap must not corrupt cNvPr/@name.";
        EXPECT_EQ("{A1B2C3D4-E5F6-7890-ABCD-EF1234567890}", creationIdValue);

        ASSERT_FALSE(blipRId.empty());
        ASSERT_FALSE(chartRId.empty());
        EXPECT_NE(blipRId, chartRId) << "rId1 <-> rId2 swap must not collapse both references onto one rId.";
        EXPECT_EQ("rId1", blipRId);
        EXPECT_EQ("rId2", chartRId);

        ASSERT_NE(d1Rels.end(), d1Rels.find(blipRId));
        EXPECT_EQ(kImageRelType, d1Rels.at(blipRId).type);
        const std::string savedImagePath = ResolveRelativePartPath("xl/drawings", d1Rels.at(blipRId).target);
        EXPECT_EQ(groupPngBytes, ReadEntryBytes(outPath, savedImagePath));

        ASSERT_NE(d1Rels.end(), d1Rels.find(chartRId));
        EXPECT_EQ(kChartRelType, d1Rels.at(chartRId).type);
        const std::string savedChartPath = ResolveRelativePartPath("xl/drawings", d1Rels.at(chartRId).target);
        ASSERT_TRUE(Package::EntryExists(outPath, savedChartPath));
        EXPECT_TRUE(Contains(Package::ReadEntryText(outPath, savedChartPath), "Group Embedded Chart"));
    }

    // Reload saved file and confirm clean round-trip on both sheets.
    {
        Workbook reloaded(outPath.string());
        EXPECT_EQ(1, reloaded.GetWorksheets()[0].GetShapes().GetCount());
        EXPECT_EQ(0, reloaded.GetWorksheets()[0].GetPictures().GetCount());
        EXPECT_EQ(0, reloaded.GetWorksheets()[0].GetCharts().GetCount());
        EXPECT_EQ("rId1", reloaded.GetWorksheets()[0].GetShapes()[0].GetName());

        EXPECT_EQ(1, reloaded.GetWorksheets()[1].GetPictures().GetCount());
        EXPECT_EQ(1, reloaded.GetWorksheets()[1].GetShapes().GetCount());
        EXPECT_EQ(1, reloaded.GetWorksheets()[1].GetCharts().GetCount());
        EXPECT_LE(reloaded.GetWorksheets()[1].GetPictures()[0].GetLowerRightRow(), 1048575);
        EXPECT_LE(reloaded.GetWorksheets()[1].GetPictures()[0].GetLowerRightColumn(), 16383);
    }
}

TEST(V267DrawingsAndChartsTests, ChartExAndChartCompanionFilesCrossDirectoryUserShapesRoundTrip)
{
    TempDir temp("v267-chartex-companions-usershapes");
    const auto inPath = temp.Path("chartex-in.xlsx");
    const auto out1Path = temp.Path("chartex-out1.xlsx");
    const auto out2Path = temp.Path("chartex-out2.xlsx");

    const std::string sheetXml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
        "<sheetData>"
        "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>Cat</t></is></c><c r=\"B1\" t=\"inlineStr\"><is><t>Val</t></is></c></row>"
        "<row r=\"2\"><c r=\"A2\" t=\"inlineStr\"><is><t>Start</t></is></c><c r=\"B2\"><v>100</v></c></row>"
        "<row r=\"3\"><c r=\"A3\" t=\"inlineStr\"><is><t>Delta</t></is></c><c r=\"B3\"><v>-25</v></c></row>"
        "<row r=\"4\"><c r=\"A4\" t=\"inlineStr\"><is><t>End</t></is></c><c r=\"B4\"><v>75</v></c></row>"
        "</sheetData>"
        "<drawing r:id=\"rId1\"/>"
        "</worksheet>";

    const std::string sheetRels =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"/>"
        "</Relationships>";

    const std::string drawingXml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
        "xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" "
        "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">"
        "<xdr:twoCellAnchor>"
        "<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
        "<xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
        "<xdr:graphicFrame macro=\"\">"
        "<xdr:nvGraphicFramePr><xdr:cNvPr id=\"2\" name=\"Standard Column\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>"
        "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>"
        "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">"
        "<c:chart r:id=\"rId1\"/>"
        "</a:graphicData></a:graphic>"
        "</xdr:graphicFrame>"
        "<xdr:clientData/>"
        "</xdr:twoCellAnchor>"
        "<xdr:twoCellAnchor>"
        "<xdr:from><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
        "<xdr:to><xdr:col>13</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
        "<mc:AlternateContent>"
        "<mc:Choice xmlns:cx1=\"http://schemas.microsoft.com/office/drawing/2015/9/8/chartex\" Requires=\"cx1\">"
        "<xdr:graphicFrame macro=\"\">"
        "<xdr:nvGraphicFramePr><xdr:cNvPr id=\"3\" name=\"Waterfall ChartEx\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>"
        "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>"
        "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/drawing/2014/chartex\">"
        "<cx:chart xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\" r:id=\"rId2\"/>"
        "</a:graphicData></a:graphic>"
        "</xdr:graphicFrame>"
        "</mc:Choice>"
        "<mc:Fallback>"
        "<xdr:sp macro=\"\" textlink=\"\">"
        "<xdr:nvSpPr><xdr:cNvPr id=\"0\" name=\"\"/><xdr:cNvSpPr/></xdr:nvSpPr>"
        "<xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr>"
        "</xdr:sp>"
        "</mc:Fallback>"
        "</mc:AlternateContent>"
        "<xdr:clientData/>"
        "</xdr:twoCellAnchor>"
        "</xdr:wsDr>";

    const std::string drawingRels =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart1.xml\"/>"
        "<Relationship Id=\"rId2\" Type=\"http://schemas.microsoft.com/office/2014/relationships/chartEx\" Target=\"../charts/chartEx1.xml\"/>"
        "</Relationships>";

    const std::string chart1Rels =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        "<Relationship Id=\"rId1\" Type=\"http://schemas.microsoft.com/office/2011/relationships/chartStyle\" Target=\"style1.xml\"/>"
        "<Relationship Id=\"rId2\" Type=\"http://schemas.microsoft.com/office/2011/relationships/chartColorStyle\" Target=\"colors1.xml\"/>"
        "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes\" Target=\"../drawings/drawing2.xml\"/>"
        "</Relationships>";

    const std::string style1Xml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<cs:chartStyle xmlns:cs=\"http://schemas.microsoft.com/office/drawing/2012/chartStyle\" id=\"201\"/>";

    const std::string colors1Xml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<cs:colorStyle xmlns:cs=\"http://schemas.microsoft.com/office/drawing/2012/chartStyle\" meth=\"cycle\" id=\"10\"/>";

    const std::string userShapesXml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<c:userShapes xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" "
        "xmlns:cdr=\"http://schemas.openxmlformats.org/drawingml/2006/chartDrawing\" "
        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">"
        "<cdr:relSizeAnchor><cdr:from><cdr:x>0.1</cdr:x><cdr:y>0.1</cdr:y></cdr:from>"
        "<cdr:to><cdr:x>0.3</cdr:x><cdr:y>0.2</cdr:y></cdr:to>"
        "<cdr:sp macro=\"\" textlink=\"\"><cdr:nvSpPr><cdr:cNvPr id=\"9\" name=\"Callout\"/><cdr:cNvSpPr/></cdr:nvSpPr>"
        "<cdr:spPr><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></cdr:spPr></cdr:sp>"
        "</cdr:relSizeAnchor></c:userShapes>";

    Package::CreatePackage(
        inPath,
        BuildSingleSheetPackage(
            sheetXml,
            {
                {"xl/worksheets/_rels/sheet1.xml.rels", sheetRels},
                {"xl/drawings/drawing1.xml", drawingXml},
                {"xl/drawings/_rels/drawing1.xml.rels", drawingRels},
                {"xl/charts/chart1.xml", MinimalColumnChartXml("Standard Column")},
                {"xl/charts/_rels/chart1.xml.rels", chart1Rels},
                {"xl/charts/style1.xml", style1Xml},
                {"xl/charts/colors1.xml", colors1Xml},
                {"xl/drawings/drawing2.xml", userShapesXml},
                {"xl/charts/chartEx1.xml", MinimalChartExXml("waterfall")},
            },
            "<Override PartName=\"/xl/drawings/drawing1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>"
            "<Override PartName=\"/xl/drawings/drawing2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml\"/>"
            "<Override PartName=\"/xl/charts/chart1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chart+xml\"/>"
            "<Override PartName=\"/xl/charts/chartEx1.xml\" ContentType=\"application/vnd.ms-office.chartex+xml\"/>"
            "<Override PartName=\"/xl/charts/style1.xml\" ContentType=\"application/vnd.ms-office.chartstyle+xml\"/>"
            "<Override PartName=\"/xl/charts/colors1.xml\" ContentType=\"application/vnd.ms-office.chartcolorstyle+xml\"/>"));

    // Load -> Save #1 -> Load -> Save #2.
    {
        Workbook loaded1(inPath.string());
        const auto& charts1 = loaded1.GetWorksheets()[0].GetCharts();
        ASSERT_EQ(2, charts1.GetCount());
        EXPECT_EQ(ChartType::Column, charts1[0].GetChartType());
        EXPECT_EQ(ChartType::Waterfall, charts1[1].GetChartType());
        EXPECT_EQ(0, loaded1.GetWorksheets()[0].GetShapes().GetCount());
        loaded1.Save(out1Path.string());
    }

    {
        Workbook loaded2(out1Path.string());
        const auto& charts2 = loaded2.GetWorksheets()[0].GetCharts();
        ASSERT_EQ(2, charts2.GetCount());
        EXPECT_EQ(ChartType::Column, charts2[0].GetChartType());
        EXPECT_EQ(ChartType::Waterfall, charts2[1].GetChartType());
        loaded2.Save(out2Path.string());
    }

    // Verify package structure, content types, non-colliding drawing2.xml, and companions on both saves.
    for (const auto& savedPath : {out1Path, out2Path}) {
        const auto overrides = LoadContentTypeOverrides(savedPath);

        // Worksheet drawing is drawing1.xml; chart userShapes is drawing2.xml with chartshapes+xml override.
        ASSERT_TRUE(Package::EntryExists(savedPath, "xl/drawings/drawing1.xml"));
        ASSERT_TRUE(Package::EntryExists(savedPath, "xl/drawings/drawing2.xml"));
        EXPECT_EQ(kDrawingContentType, overrides.at("/xl/drawings/drawing1.xml"));
        EXPECT_EQ(kChartUserShapesContentType, overrides.at("/xl/drawings/drawing2.xml"));
        EXPECT_TRUE(Contains(Package::ReadEntryText(savedPath, "xl/drawings/drawing2.xml"), "Callout"));

        // Standard chart1.xml + companion rels (style1.xml, colors1.xml, ../drawings/drawing2.xml).
        ASSERT_TRUE(Package::EntryExists(savedPath, "xl/charts/chart1.xml"));
        ASSERT_TRUE(Package::EntryExists(savedPath, "xl/charts/_rels/chart1.xml.rels"));
        EXPECT_EQ(kChartContentType, overrides.at("/xl/charts/chart1.xml"));

        const auto c1Rels = LoadRelsMap(savedPath, "xl/charts/_rels/chart1.xml.rels");
        ASSERT_EQ(3u, c1Rels.size());
        bool hasStyle = false;
        bool hasColors = false;
        bool hasUserShapes = false;
        for (const auto& kv : c1Rels) {
            const auto& rel = kv.second;
            const std::string targetPath = ResolveRelativePartPath("xl/charts", rel.target);
            ASSERT_TRUE(Package::EntryExists(savedPath, targetPath)) << targetPath;
            if (rel.type == kChartStyleRelType) {
                hasStyle = true;
                EXPECT_EQ("xl/charts/style1.xml", targetPath);
                EXPECT_EQ(kChartStyleContentType, overrides.at("/" + targetPath));
                EXPECT_TRUE(Contains(Package::ReadEntryText(savedPath, targetPath), "id=\"201\""));
            } else if (rel.type == kChartColorStyleRelType) {
                hasColors = true;
                EXPECT_EQ("xl/charts/colors1.xml", targetPath);
                EXPECT_EQ(kChartColorStyleContentType, overrides.at("/" + targetPath));
                EXPECT_TRUE(Contains(Package::ReadEntryText(savedPath, targetPath), "meth=\"cycle\""));
            } else if (rel.type == kChartUserShapesRelType) {
                hasUserShapes = true;
                EXPECT_EQ("xl/drawings/drawing2.xml", targetPath);
                EXPECT_EQ(kChartUserShapesContentType, overrides.at("/" + targetPath));
            }
        }
        EXPECT_TRUE(hasStyle);
        EXPECT_TRUE(hasColors);
        EXPECT_TRUE(hasUserShapes);

        // ChartEx relationship in drawing1.xml.rels points to an existing chartEx XML with Waterfall layout.
        const auto d1Rels = LoadRelsMap(savedPath, "xl/drawings/_rels/drawing1.xml.rels");
        ASSERT_EQ(2u, d1Rels.size());
        std::string chartExPart;
        for (const auto& kv : d1Rels) {
            if (kv.second.type == kChartExRelType) {
                chartExPart = ResolveRelativePartPath("xl/drawings", kv.second.target);
            }
        }
        ASSERT_FALSE(chartExPart.empty());
        EXPECT_TRUE(Contains(chartExPart, "xl/charts/chartEx"));
        ASSERT_TRUE(Package::EntryExists(savedPath, chartExPart));
        EXPECT_EQ(kChartExContentType, overrides.at("/" + chartExPart));
        const auto chartExRoot = LoadXmlRoot(savedPath, chartExPart);
        bool foundWaterfallSeries = false;
        for (const auto& elem : chartExRoot.GetDescendantsAndSelf()) {
            if (elem.GetName() == ChartExNs + "series" && elem.GetAttribute("layoutId").GetValue() == "waterfall") {
                foundWaterfallSeries = true;
            }
        }
        EXPECT_TRUE(foundWaterfallSeries);
    }

    // Also verify Treemap ChartEx detection on load.
    {
        const auto treemapPath = temp.Path("chartex-treemap.xlsx");
        const std::string treemapDrawing =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
            "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
            "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">"
            "<xdr:twoCellAnchor>"
            "<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
            "<xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
            "<mc:AlternateContent><mc:Choice xmlns:cx1=\"http://schemas.microsoft.com/office/drawing/2015/9/8/chartex\" Requires=\"cx1\">"
            "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"2\" name=\"Treemap\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>"
            "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>"
            "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/drawing/2014/chartex\">"
            "<cx:chart xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\" r:id=\"rId1\"/>"
            "</a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice></mc:AlternateContent>"
            "<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>";
        const std::string treemapDrawingRels =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            "<Relationship Id=\"rId1\" Type=\"http://schemas.microsoft.com/office/2014/relationships/chartEx\" Target=\"../charts/chartEx1.xml\"/>"
            "</Relationships>";

        Package::CreatePackage(
            treemapPath,
            BuildSingleSheetPackage(
                sheetXml,
                {
                    {"xl/worksheets/_rels/sheet1.xml.rels", sheetRels},
                    {"xl/drawings/drawing1.xml", treemapDrawing},
                    {"xl/drawings/_rels/drawing1.xml.rels", treemapDrawingRels},
                    {"xl/charts/chartEx1.xml", MinimalChartExXml("treemap")},
                },
                "<Override PartName=\"/xl/drawings/drawing1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>"
                "<Override PartName=\"/xl/charts/chartEx1.xml\" ContentType=\"application/vnd.ms-office.chartex+xml\"/>"));

        Workbook wb(treemapPath.string());
        ASSERT_EQ(1, wb.GetWorksheets()[0].GetCharts().GetCount());
        EXPECT_EQ(ChartType::Treemap, wb.GetWorksheets()[0].GetCharts()[0].GetChartType());
    }
}

TEST(V267DrawingsAndChartsTests, FullFeaturedWorksheetIntegrationMix01AndThreeSaveIdempotency)
{
    TempDir temp("v267-mix01-three-save-idempotency");
    const auto save1Path = temp.Path("mix01-save1.xlsx");
    const auto save2Path = temp.Path("mix01-save2.xlsx");
    const auto save3Path = temp.Path("mix01-save3.xlsx");

    const auto pngBytes = MakePngBytes(0xC3);

    // Build full-featured single worksheet:
    // 2 external hyperlinks + 1 internal hyperlink, 2 tables, 1 picture, 1 shape, 1 chart, 1 comment.
    {
        Workbook workbook;
        auto& sheet = workbook.GetWorksheets()[0];
        auto& cells = sheet.GetCells();

        // Table 1 data (A1:B3) + Table 2 data (D1:E3).
        cells["A1"].PutValue("Region");
        cells["B1"].PutValue("Revenue");
        cells["A2"].PutValue("North");
        cells["B2"].PutValue(120.0);
        cells["A3"].PutValue("South");
        cells["B3"].PutValue(180.0);

        cells["D1"].PutValue("Metric");
        cells["E1"].PutValue("Score");
        cells["D2"].PutValue("NPS");
        cells["E2"].PutValue(72.0);
        cells["D3"].PutValue("CSAT");
        cells["E3"].PutValue(91.0);

        // Hyperlinks (2 external + 1 internal).
        cells["A5"].PutValue("Docs");
        cells["A6"].PutValue("Portal");
        cells["A7"].PutValue("Top");
        sheet.GetHyperlinks().Add("A5", 1, 1, "https://example.com/docs");
        sheet.GetHyperlinks().Add("A6", 1, 1, "https://example.com/portal");
        sheet.GetHyperlinks().Add("A7", 1, 1, "#Sheet1!A1");

        // Tables.
        sheet.GetListObjects().Add("A1", "B3", true);
        sheet.GetListObjects().Add("D1", "E3", true);

        // Picture + Shape + Chart (shared drawing1.xml).
        const int picIdx = sheet.GetPictures().Add(10, 0, 14, 2, pngBytes);
        sheet.GetPictures()[picIdx].SetName("MixLogo");
        const int shpIdx = sheet.GetShapes().Add(10, 3, 14, 5, AutoShapeType::RoundedRectangle);
        sheet.GetShapes()[shpIdx].SetName("MixCallout");
        sheet.GetCharts().Add(ChartType::Column, "Sheet1!$B$2:$B$3", 10, 6, 20, 11);

        // Comment.
        auto comment = sheet.GetComments().Add("B2");
        comment.SetAuthor("Analyst");
        comment.SetNote("Verified Q4 revenue");
        comment.SetIsVisible(true);

        workbook.Save(save1Path.string());
    }

    // 1. Verify exact sheet1.xml.rels rId ordering:
    //    Hyperlinks [1..2] -> Tables [3..4] -> Drawing [5] -> Comments [6] -> VmlDrawing [7].
    {
        const auto rels = LoadRelsMap(save1Path, "xl/worksheets/_rels/sheet1.xml.rels");
        ASSERT_EQ(7u, rels.size()) << "Internal hyperlink must not allocate a relationship Id.";

        EXPECT_EQ(kHyperlinkRelType, rels.at("rId1").type);
        EXPECT_EQ("External", rels.at("rId1").targetMode);
        EXPECT_EQ(kHyperlinkRelType, rels.at("rId2").type);
        EXPECT_EQ("External", rels.at("rId2").targetMode);

        EXPECT_EQ(kTableRelType, rels.at("rId3").type);
        EXPECT_EQ("../tables/table1.xml", rels.at("rId3").target);
        EXPECT_EQ(kTableRelType, rels.at("rId4").type);
        EXPECT_EQ("../tables/table2.xml", rels.at("rId4").target);

        EXPECT_EQ(kDrawingRelType, rels.at("rId5").type);
        EXPECT_EQ("../drawings/drawing1.xml", rels.at("rId5").target);

        EXPECT_EQ(kCommentsRelType, rels.at("rId6").type);
        EXPECT_EQ("../comments1.xml", rels.at("rId6").target);

        EXPECT_EQ(kVmlDrawingRelType, rels.at("rId7").type);
        EXPECT_EQ("../drawings/vmlDrawing1.vml", rels.at("rId7").target);
    }

    // 2. Verify sheet1.xml tail XSD sequence: <hyperlinks> -> <drawing> -> <legacyDrawing> -> <tableParts>.
    {
        const auto wsRoot = LoadXmlRoot(save1Path, "xl/worksheets/sheet1.xml");
        const auto order = DirectChildLocalNames(wsRoot);

        const auto idxHyperlinks = FindElementOrderIndex(order, "hyperlinks");
        const auto idxDrawing = FindElementOrderIndex(order, "drawing");
        const auto idxLegacyDrawing = FindElementOrderIndex(order, "legacyDrawing");
        const auto idxTableParts = FindElementOrderIndex(order, "tableParts");

        ASSERT_GE(idxHyperlinks, 0);
        ASSERT_GE(idxDrawing, 0);
        ASSERT_GE(idxLegacyDrawing, 0);
        ASSERT_GE(idxTableParts, 0);

        EXPECT_LT(idxHyperlinks, idxDrawing);
        EXPECT_LT(idxDrawing, idxLegacyDrawing);
        EXPECT_LT(idxLegacyDrawing, idxTableParts);

        EXPECT_EQ("rId5", wsRoot.GetElement(MainNs + "drawing").GetAttribute(RelNs + "id").GetValue());
        EXPECT_EQ("rId7", wsRoot.GetElement(MainNs + "legacyDrawing").GetAttribute(RelNs + "id").GetValue());
        const auto tableParts = wsRoot.GetElement(MainNs + "tableParts").GetElements(MainNs + "tablePart");
        ASSERT_EQ(2u, tableParts.size());
        EXPECT_EQ("rId3", tableParts[0].GetAttribute(RelNs + "id").GetValue());
        EXPECT_EQ("rId4", tableParts[1].GetAttribute(RelNs + "id").GetValue());
    }

    // 3. Run Save -> Load -> Save -> Load -> Save (3 consecutive saves) and verify zero drift.
    {
        Workbook loaded1(save1Path.string());
        loaded1.Save(save2Path.string());

        Workbook loaded2(save2Path.string());
        loaded2.Save(save3Path.string());
    }

    auto sortedEntries = [](const std::filesystem::path& path) {
        auto names = Package::ListEntryNames(ReadAllBytes(path));
        std::sort(names.begin(), names.end());
        return names;
    };

    const auto entries1 = sortedEntries(save1Path);
    const auto entries2 = sortedEntries(save2Path);
    const auto entries3 = sortedEntries(save3Path);
    EXPECT_EQ(entries1, entries2);
    EXPECT_EQ(entries2, entries3);

    auto cellXfCount = [](const std::filesystem::path& path) {
        const auto stylesRoot = LoadXmlRoot(path, "xl/styles.xml");
        const auto cellXfs = stylesRoot.GetElement(MainNs + "cellXfs");
        return cellXfs.IsNull() ? std::size_t{0} : cellXfs.GetElements(MainNs + "xf").size();
    };
    EXPECT_EQ(cellXfCount(save1Path), cellXfCount(save2Path));
    EXPECT_EQ(cellXfCount(save2Path), cellXfCount(save3Path));

    // Reload final 3rd save and assert all feature collections remained intact.
    {
        Workbook loaded3(save3Path.string());
        const auto& sheet = loaded3.GetWorksheets()[0];
        EXPECT_EQ(3, sheet.GetHyperlinks().GetCount());
        EXPECT_EQ(2, sheet.GetListObjects().GetCount());
        ASSERT_EQ(1, sheet.GetPictures().GetCount());
        EXPECT_EQ("MixLogo", sheet.GetPictures()[0].GetName());
        EXPECT_EQ(pngBytes, sheet.GetPictures()[0].GetData());
        ASSERT_EQ(1, sheet.GetShapes().GetCount());
        EXPECT_EQ("MixCallout", sheet.GetShapes()[0].GetName());
        EXPECT_EQ(AutoShapeType::RoundedRectangle, sheet.GetShapes()[0].GetAutoShapeType());
        ASSERT_EQ(1, sheet.GetCharts().GetCount());
        EXPECT_EQ(ChartType::Column, sheet.GetCharts()[0].GetChartType());
        ASSERT_EQ(1, sheet.GetComments().GetCount());
        ASSERT_TRUE(sheet.GetComments()["B2"].has_value());
        EXPECT_EQ("Verified Q4 revenue", sheet.GetComments()["B2"]->GetNote());
        EXPECT_TRUE(sheet.GetComments()["B2"]->GetIsVisible());
    }
}

TEST(V267DrawingsAndChartsTests, PicturesAndChartsRecoverableLoadDiagnostics)
{
    TempDir temp("v267-pic-cht-diagnostics");

    const std::string sheetWithDrawingXml =
        "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
        "<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>"
        "<drawing r:id=\"rId1\"/>"
        "</worksheet>";

    // 1. PIC-R001: Referenced drawing part is missing from package.
    {
        const auto path = temp.Path("diag-pic-r001.xlsx");
        const std::string sheetRels =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/missing_drawing.xml\"/>"
            "</Relationships>";

        Package::CreatePackage(
            path,
            BuildSingleSheetPackage(
                sheetWithDrawingXml,
                {{"xl/worksheets/_rels/sheet1.xml.rels", sheetRels}}));

        Workbook wb(path.string());
        EXPECT_TRUE(HasDiagnosticCode(wb.GetLoadDiagnostics(), "PIC-R001"));
        EXPECT_EQ(0, wb.GetWorksheets()[0].GetPictures().GetCount());
        EXPECT_EQ(0, wb.GetWorksheets()[0].GetCharts().GetCount());
    }

    // 2. PIC-L001: Unresolved image rId AND missing media target part; valid picture still loads.
    {
        const auto path = temp.Path("diag-pic-l001.xlsx");
        const auto validPng = MakePngBytes(0xD4);
        const std::string sheetRels =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"/>"
            "</Relationships>";
        const std::string drawingXml =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
            "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
            "<xdr:twoCellAnchor>"
            "<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
            "<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
            "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"2\" name=\"UnresolvedRIdPic\"/><xdr:cNvPicPr/></xdr:nvPicPr>"
            "<xdr:blipFill><a:blip r:embed=\"rId99\"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/>"
            "</xdr:twoCellAnchor>"
            "<xdr:twoCellAnchor>"
            "<xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
            "<xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
            "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"3\" name=\"MissingMediaPic\"/><xdr:cNvPicPr/></xdr:nvPicPr>"
            "<xdr:blipFill><a:blip r:embed=\"rId1\"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/>"
            "</xdr:twoCellAnchor>"
            "<xdr:twoCellAnchor>"
            "<xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
            "<xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
            "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"4\" name=\"ValidPic\"/><xdr:cNvPicPr/></xdr:nvPicPr>"
            "<xdr:blipFill><a:blip r:embed=\"rId2\"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/>"
            "</xdr:twoCellAnchor>"
            "</xdr:wsDr>";
        const std::string drawingRels =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/missing.png\"/>"
            "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/valid.png\"/>"
            "</Relationships>";

        Package::CreatePackage(
            path,
            BuildSingleSheetPackage(
                sheetWithDrawingXml,
                {
                    {"xl/worksheets/_rels/sheet1.xml.rels", sheetRels},
                    {"xl/drawings/drawing1.xml", drawingXml},
                    {"xl/drawings/_rels/drawing1.xml.rels", drawingRels},
                    {"xl/media/valid.png", BytesToString(validPng)},
                }));

        Workbook wb(path.string());
        EXPECT_GE(CountDiagnosticCode(wb.GetLoadDiagnostics(), "PIC-L001"), 2);
        ASSERT_EQ(1, wb.GetWorksheets()[0].GetPictures().GetCount());
        EXPECT_EQ("ValidPic", wb.GetWorksheets()[0].GetPictures()[0].GetName());
        EXPECT_EQ(validPng, wb.GetWorksheets()[0].GetPictures()[0].GetData());
    }

    // 3. CHT-L001 (unresolved chart rId), CHT-R001 (missing chart part),
    //    CHT-R002 (missing chart companion image), CHT-R003 (empty chart companion image).
    {
        const auto path = temp.Path("diag-cht-all.xlsx");
        const std::string sheetRels =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"/>"
            "</Relationships>";
        const std::string drawingXml =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
            "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
            "xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">"
            "<xdr:twoCellAnchor>"
            "<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
            "<xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
            "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"2\" name=\"UnresolvedChart\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>"
            "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>"
            "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart r:id=\"rId99\"/></a:graphicData></a:graphic>"
            "</xdr:graphicFrame><xdr:clientData/>"
            "</xdr:twoCellAnchor>"
            "<xdr:twoCellAnchor>"
            "<xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
            "<xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
            "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"3\" name=\"MissingChartPart\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>"
            "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>"
            "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart r:id=\"rId1\"/></a:graphicData></a:graphic>"
            "</xdr:graphicFrame><xdr:clientData/>"
            "</xdr:twoCellAnchor>"
            "<xdr:twoCellAnchor>"
            "<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
            "<xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
            "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"4\" name=\"ValidChartWithBrokenCompanions\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>"
            "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>"
            "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart r:id=\"rId2\"/></a:graphicData></a:graphic>"
            "</xdr:graphicFrame><xdr:clientData/>"
            "</xdr:twoCellAnchor>"
            "</xdr:wsDr>";
        const std::string drawingRels =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/missing_chart.xml\"/>"
            "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart1.xml\"/>"
            "</Relationships>";
        const std::string chart1Rels =
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/missing_bg.png\"/>"
            "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/empty_bg.png\"/>"
            "</Relationships>";

        Package::CreatePackage(
            path,
            BuildSingleSheetPackage(
                sheetWithDrawingXml,
                {
                    {"xl/worksheets/_rels/sheet1.xml.rels", sheetRels},
                    {"xl/drawings/drawing1.xml", drawingXml},
                    {"xl/drawings/_rels/drawing1.xml.rels", drawingRels},
                    {"xl/charts/chart1.xml", MinimalColumnChartXml("Chart With Broken Companions")},
                    {"xl/charts/_rels/chart1.xml.rels", chart1Rels},
                    {"xl/media/empty_bg.png", std::string()},
                }));

        Workbook wb(path.string());
        const auto& diag = wb.GetLoadDiagnostics();
        EXPECT_TRUE(HasDiagnosticCode(diag, "CHT-L001"));
        EXPECT_TRUE(HasDiagnosticCode(diag, "CHT-R001"));
        EXPECT_TRUE(HasDiagnosticCode(diag, "CHT-R002"));
        EXPECT_TRUE(HasDiagnosticCode(diag, "CHT-R003"));

        ASSERT_EQ(1, wb.GetWorksheets()[0].GetCharts().GetCount());
        EXPECT_EQ("ValidChartWithBrokenCompanions", wb.GetWorksheets()[0].GetCharts()[0].GetName());
        EXPECT_EQ(ChartType::Column, wb.GetWorksheets()[0].GetCharts()[0].GetChartType());
    }
}
