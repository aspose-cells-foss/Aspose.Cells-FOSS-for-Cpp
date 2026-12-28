#include "ChartXmlTemplates.h"

#include "aspose/cells_foss/UnsupportedFeatureException.h"

#include <cctype>
#include <string>
#include <string_view>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

namespace {

constexpr std::string_view kChartNsUri =
    "http://schemas.openxmlformats.org/drawingml/2006/chart";
constexpr std::string_view kDrawingNsUri =
    "http://schemas.openxmlformats.org/drawingml/2006/main";
constexpr std::string_view kRelNsUri =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

std::string EscapeXmlText(std::string_view text)
{
    std::string out;
    out.reserve(text.size());
    for (const char ch : text) {
        switch (ch) {
        case '&':  out += "&amp;"; break;
        case '<':  out += "&lt;";  break;
        case '>':  out += "&gt;";  break;
        default:   out.push_back(ch); break;
        }
    }
    return out;
}

const char* ChartTypeName(ChartType type) noexcept
{
    switch (type) {
    case ChartType::Bar: return "Bar";
    case ChartType::Column: return "Column";
    case ChartType::Line: return "Line";
    case ChartType::Area: return "Area";
    case ChartType::Pie: return "Pie";
    case ChartType::Doughnut: return "Doughnut";
    case ChartType::Scatter: return "Scatter";
    case ChartType::Bubble: return "Bubble";
    case ChartType::Radar: return "Radar";
    case ChartType::Stock: return "Stock";
    case ChartType::Bar3D: return "Bar3D";
    case ChartType::Column3D: return "Column3D";
    case ChartType::Line3D: return "Line3D";
    case ChartType::Area3D: return "Area3D";
    case ChartType::Pie3D: return "Pie3D";
    case ChartType::Surface3D: return "Surface3D";
    case ChartType::SurfaceWireframe3D: return "SurfaceWireframe3D";
    case ChartType::Contour: return "Contour";
    case ChartType::Waterfall: return "Waterfall";
    case ChartType::Treemap: return "Treemap";
    case ChartType::Sunburst: return "Sunburst";
    case ChartType::Histogram: return "Histogram";
    case ChartType::BoxAndWhisker: return "BoxAndWhisker";
    case ChartType::Funnel: return "Funnel";
    case ChartType::Map: return "Map";
    default: return "Unknown";
    }
}

std::string Header()
{
    std::string out;
    out.reserve(256);
    out += "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";
    out += "<c:chartSpace xmlns:c=\"";
    out += kChartNsUri;
    out += "\" xmlns:a=\"";
    out += kDrawingNsUri;
    out += "\" xmlns:r=\"";
    out += kRelNsUri;
    out += "\">\r\n";
    out += "  <c:lang val=\"en-US\"/>\r\n";
    return out;
}

std::string Footer()
{
    return "</c:chartSpace>";
}

std::string TitleXml(std::string_view chartTitle)
{
    if (chartTitle.empty()) {
        return "    <c:autoTitleDeleted val=\"1\"/>\r\n";
    }
    return "    <c:title>"
           "<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>" +
           EscapeXmlText(chartTitle) +
           "</a:t></a:r></a:p></c:rich></c:tx>"
           "<c:overlay val=\"0\"/>"
           "</c:title>\r\n"
           "    <c:autoTitleDeleted val=\"0\"/>\r\n";
}

std::string SeriesWithVal(std::string_view escapedDataRange, int idx = 0)
{
    const std::string idxStr = std::to_string(idx);
    return "        <c:ser>"
           "<c:idx val=\"" + idxStr + "\"/>"
           "<c:order val=\"" + idxStr + "\"/>"
           "<c:val><c:numRef><c:f>" + std::string(escapedDataRange) + "</c:f>"
           "<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"0\"/></c:numCache>"
           "</c:numRef></c:val>"
           "</c:ser>\r\n";
}

std::string CatAxValAx()
{
    return "      <c:catAx>"
           "<c:axId val=\"1\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling>"
           "<c:delete val=\"0\"/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/>"
           "</c:catAx>\r\n"
           "      <c:valAx>"
           "<c:axId val=\"2\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling>"
           "<c:delete val=\"0\"/><c:axPos val=\"l\"/><c:crossAx val=\"1\"/>"
           "</c:valAx>\r\n";
}

// Series axis (depth axis) required by 3D chart types that declare three axIds.
std::string SerAx(bool deleted)
{
    return std::string("      <c:serAx>"
           "<c:axId val=\"3\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling>"
           "<c:delete val=\"") + (deleted ? "1" : "0") +
           "\"/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/>"
           "</c:serAx>\r\n";
}

std::string ValAxValAx()
{
    return "      <c:valAx>"
           "<c:axId val=\"1\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling>"
           "<c:delete val=\"0\"/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/>"
           "</c:valAx>\r\n"
           "      <c:valAx>"
           "<c:axId val=\"2\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling>"
           "<c:delete val=\"0\"/><c:axPos val=\"l\"/><c:crossAx val=\"1\"/>"
           "</c:valAx>\r\n";
}

std::string Legend()
{
    return "    <c:legend><c:legendPos val=\"b\"/><c:overlay val=\"0\"/></c:legend>\r\n"
           "    <c:plotVisOnly val=\"1\"/>\r\n";
}

std::string BuildBarInner(std::string_view escapedRange, std::string_view barDir, std::string_view grouping)
{
    return "      <c:barChart>"
           "<c:barDir val=\"" + std::string(barDir) + "\"/>"
           "<c:grouping val=\"" + std::string(grouping) + "\"/>"
           "<c:varyColors val=\"0\"/>\r\n" +
           SeriesWithVal(escapedRange) +
           "        <c:axId val=\"1\"/><c:axId val=\"2\"/>"
           "</c:barChart>\r\n";
}

std::string BuildLineInner(std::string_view escapedRange, std::string_view grouping)
{
    return "      <c:lineChart>"
           "<c:grouping val=\"" + std::string(grouping) + "\"/>"
           "<c:varyColors val=\"0\"/>\r\n" +
           SeriesWithVal(escapedRange) +
           "        <c:axId val=\"1\"/><c:axId val=\"2\"/>"
           "</c:lineChart>\r\n";
}

std::string BuildAreaInner(std::string_view escapedRange, std::string_view grouping)
{
    return "      <c:areaChart>"
           "<c:grouping val=\"" + std::string(grouping) + "\"/>"
           "<c:varyColors val=\"0\"/>\r\n" +
           SeriesWithVal(escapedRange) +
           "        <c:axId val=\"1\"/><c:axId val=\"2\"/>"
           "</c:areaChart>\r\n";
}

std::string BuildBar3DInner(std::string_view escapedRange, std::string_view barDir, std::string_view grouping)
{
    return "      <c:bar3DChart>"
           "<c:barDir val=\"" + std::string(barDir) + "\"/>"
           "<c:grouping val=\"" + std::string(grouping) + "\"/>"
           "<c:varyColors val=\"0\"/>\r\n" +
           SeriesWithVal(escapedRange) +
           "        <c:axId val=\"1\"/><c:axId val=\"2\"/><c:axId val=\"3\"/>"
           "</c:bar3DChart>\r\n";
}

std::string BuildLine3DInner(std::string_view escapedRange)
{
    return "      <c:line3DChart>"
           "<c:grouping val=\"standard\"/>"
           "<c:varyColors val=\"0\"/>\r\n" +
           SeriesWithVal(escapedRange) +
           "        <c:axId val=\"1\"/><c:axId val=\"2\"/><c:axId val=\"3\"/>"
           "</c:line3DChart>\r\n";
}

std::string BuildArea3DInner(std::string_view escapedRange, std::string_view grouping)
{
    return "      <c:area3DChart>"
           "<c:grouping val=\"" + std::string(grouping) + "\"/>"
           "<c:varyColors val=\"0\"/>\r\n" +
           SeriesWithVal(escapedRange) +
           "        <c:axId val=\"1\"/><c:axId val=\"2\"/><c:axId val=\"3\"/>"
           "</c:area3DChart>\r\n";
}

std::string BuildWithAxes(std::string_view chartTitle, const std::string& chartInner)
{
    return Header() +
           "  <c:chart>\r\n" +
           TitleXml(chartTitle) +
           "    <c:plotArea>\r\n"
           "      <c:layout/>\r\n" +
           chartInner +
           CatAxValAx() +
           "    </c:plotArea>\r\n" +
           Legend() +
           "  </c:chart>\r\n" +
           Footer();
}

std::string BuildWithAxes3D(std::string_view chartTitle, const std::string& chartInner)
{
    return Header() +
           "  <c:chart>\r\n" +
           TitleXml(chartTitle) +
           "    <c:view3D><c:rotX val=\"15\"/><c:rotY val=\"20\"/><c:perspective val=\"30\"/></c:view3D>\r\n"
           "    <c:plotArea>\r\n"
           "      <c:layout/>\r\n" +
           chartInner +
           CatAxValAx() +
           SerAx(true) +
           "    </c:plotArea>\r\n" +
           Legend() +
           "  </c:chart>\r\n" +
           Footer();
}

std::string BuildPieStyle(std::string_view escapedRange, std::string_view chartTitle,
                          std::string_view elementName, int holeSize = 0)
{
    const std::string holeSizeElem =
        holeSize > 0 ? (" <c:holeSize val=\"" + std::to_string(holeSize) + "\"/>") : std::string();
    return Header() +
           "  <c:chart>\r\n" +
           TitleXml(chartTitle) +
           "    <c:plotArea>\r\n"
           "      <c:layout/>\r\n"
           "      <c:" + std::string(elementName) + ">"
           "<c:varyColors val=\"1\"/>\r\n"
           "        <c:ser>"
           "<c:idx val=\"0\"/><c:order val=\"0\"/>"
           "<c:val><c:numRef><c:f>" + std::string(escapedRange) + "</c:f>"
           "<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"0\"/></c:numCache>"
           "</c:numRef></c:val>"
           "</c:ser>\r\n" +
           holeSizeElem +
           "      </c:" + std::string(elementName) + ">\r\n"
           "    </c:plotArea>\r\n" +
           Legend() +
           "  </c:chart>\r\n" +
           Footer();
}

std::string BuildScatterStyle(std::string_view escapedRange, std::string_view chartTitle)
{
    return Header() +
           "  <c:chart>\r\n" +
           TitleXml(chartTitle) +
           "    <c:plotArea>\r\n"
           "      <c:layout/>\r\n"
           "      <c:scatterChart>"
           "<c:scatterStyle val=\"marker\"/>"
           "<c:varyColors val=\"0\"/>\r\n"
           "        <c:ser>"
           "<c:idx val=\"0\"/><c:order val=\"0\"/>"
           "<c:yVal><c:numRef><c:f>" + std::string(escapedRange) + "</c:f>"
           "<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"0\"/></c:numCache>"
           "</c:numRef></c:yVal>"
           "</c:ser>\r\n"
           "        <c:axId val=\"1\"/><c:axId val=\"2\"/>"
           "</c:scatterChart>\r\n" +
           ValAxValAx() +
           "    </c:plotArea>\r\n" +
           Legend() +
           "  </c:chart>\r\n" +
           Footer();
}

std::string BuildBubbleStyle(std::string_view escapedRange, std::string_view chartTitle)
{
    return Header() +
           "  <c:chart>\r\n" +
           TitleXml(chartTitle) +
           "    <c:plotArea>\r\n"
           "      <c:layout/>\r\n"
           "      <c:bubbleChart>"
           "<c:varyColors val=\"0\"/>"
           "<c:showNegBubbles val=\"0\"/>\r\n"
           "        <c:ser>"
           "<c:idx val=\"0\"/><c:order val=\"0\"/>"
           "<c:yVal><c:numRef><c:f>" + std::string(escapedRange) + "</c:f>"
           "<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"0\"/></c:numCache>"
           "</c:numRef></c:yVal>"
           "<c:bubbleSize><c:numRef><c:f>" + std::string(escapedRange) + "</c:f>"
           "<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"0\"/></c:numCache>"
           "</c:numRef></c:bubbleSize>"
           "</c:ser>\r\n"
           "        <c:axId val=\"1\"/><c:axId val=\"2\"/>"
           "</c:bubbleChart>\r\n" +
           ValAxValAx() +
           "    </c:plotArea>\r\n" +
           Legend() +
           "  </c:chart>\r\n" +
           Footer();
}

std::string BuildRadarStyle(std::string_view escapedRange, std::string_view chartTitle)
{
    return Header() +
           "  <c:chart>\r\n" +
           TitleXml(chartTitle) +
           "    <c:plotArea>\r\n"
           "      <c:layout/>\r\n"
           "      <c:radarChart>"
           "<c:radarStyle val=\"marker\"/>"
           "<c:varyColors val=\"0\"/>\r\n" +
           SeriesWithVal(escapedRange) +
           "        <c:axId val=\"1\"/><c:axId val=\"2\"/>"
           "</c:radarChart>\r\n" +
           CatAxValAx() +
           "    </c:plotArea>\r\n" +
           Legend() +
           "  </c:chart>\r\n" +
           Footer();
}

struct ParsedCellRef {
    std::string colDollar;
    int colOneBased = 0;
    std::string rowPart;
};

bool TryParseA1EndPoint(std::string_view token, ParsedCellRef& out) noexcept
{
    std::size_t p = 0;
    if (p < token.size() && token[p] == '$') {
        out.colDollar = "$";
        ++p;
    } else {
        out.colDollar.clear();
    }

    int col = 0;
    int letters = 0;
    while (p < token.size() && std::isalpha(static_cast<unsigned char>(token[p]))) {
        const int d = std::toupper(static_cast<unsigned char>(token[p])) - 'A' + 1;
        col = col * 26 + d;
        ++letters;
        ++p;
    }
    if (letters == 0 || letters > 3 || p >= token.size()) {
        return false;
    }

    const std::size_t rowStart = p;
    if (p < token.size() && token[p] == '$') {
        ++p;
    }
    if (p >= token.size()) {
        return false;
    }
    for (std::size_t i = p; i < token.size(); ++i) {
        if (!std::isdigit(static_cast<unsigned char>(token[i]))) {
            return false;
        }
    }

    out.colOneBased = col;
    out.rowPart = std::string(token.substr(rowStart));
    return true;
}

std::string OneBasedColToLetters(int col)
{
    std::string rev;
    while (col > 0) {
        const int rem = (col - 1) % 26;
        rev.push_back(static_cast<char>('A' + rem));
        col = (col - 1) / 26;
    }
    return std::string(rev.rbegin(), rev.rend());
}

// Splits a multi-column A1 range (e.g. "'R&D'!$B$2:$D$6") into per-column ranges
// ("'R&D'!$B$2:$B$6", "'R&D'!$C$2:$C$6", "'R&D'!$D$2:$D$6").
std::vector<std::string> SplitMultiColumnDataRange(std::string_view rawRange)
{
    bool inQuotes = false;
    std::size_t bangPos = std::string_view::npos;
    for (std::size_t i = 0; i < rawRange.size(); ++i) {
        if (rawRange[i] == '\'') {
            inQuotes = !inQuotes;
        } else if (!inQuotes && rawRange[i] == '!') {
            bangPos = i;
        }
    }

    const std::string_view prefix = (bangPos != std::string_view::npos)
        ? rawRange.substr(0, bangPos + 1)
        : std::string_view();
    const std::string_view area = (bangPos != std::string_view::npos)
        ? rawRange.substr(bangPos + 1)
        : rawRange;

    const std::size_t colonPos = area.find(':');
    if (colonPos == std::string_view::npos) {
        return {std::string(rawRange)};
    }

    ParsedCellRef startRef;
    ParsedCellRef endRef;
    if (!TryParseA1EndPoint(area.substr(0, colonPos), startRef) ||
        !TryParseA1EndPoint(area.substr(colonPos + 1), endRef) ||
        endRef.colOneBased <= startRef.colOneBased ||
        endRef.colOneBased - startRef.colOneBased > 64) {
        return {std::string(rawRange)};
    }

    std::vector<std::string> cols;
    cols.reserve(static_cast<std::size_t>(endRef.colOneBased - startRef.colOneBased + 1));
    for (int c = startRef.colOneBased; c <= endRef.colOneBased; ++c) {
        const std::string colLetters = OneBasedColToLetters(c);
        std::string item(prefix);
        item += startRef.colDollar;
        item += colLetters;
        item += startRef.rowPart;
        item.push_back(':');
        item += endRef.colDollar;
        item += colLetters;
        item += endRef.rowPart;
        cols.push_back(std::move(item));
    }
    return cols;
}

std::string BuildStockStyle(std::string_view rawRange, std::string_view chartTitle)
{
    // Stock chart requires 4 series (Open, High, Low, Close).
    const auto colRanges = SplitMultiColumnDataRange(rawRange);
    std::string out = Header() +
                      "  <c:chart>\r\n" +
                      TitleXml(chartTitle) +
                      "    <c:plotArea>\r\n"
                      "      <c:layout/>\r\n"
                      "      <c:stockChart>\r\n";
    for (int i = 0; i < 4; ++i) {
        const std::size_t idx = static_cast<std::size_t>(i) < colRanges.size()
            ? static_cast<std::size_t>(i)
            : (colRanges.size() - 1);
        out += SeriesWithVal(EscapeXmlText(colRanges[idx]), i);
    }
    out += "        <c:axId val=\"1\"/><c:axId val=\"2\"/>"
           "</c:stockChart>\r\n" +
           CatAxValAx() +
           "    </c:plotArea>\r\n" +
           Legend() +
           "  </c:chart>\r\n" +
           Footer();
    return out;
}

std::string BuildSurface3DStyle(std::string_view rawRange, std::string_view chartTitle, bool wireframe)
{
    auto colRanges = SplitMultiColumnDataRange(rawRange);
    if (colRanges.size() == 1) {
        // Excel Surface charts require at least 2 series to form a 2D surface mesh.
        colRanges.push_back(colRanges[0]);
    }
    const std::string wireframeElem = wireframe ? "<c:wireframe val=\"1\"/>" : "<c:wireframe val=\"0\"/>";
    std::string seriesXml;
    for (std::size_t i = 0; i < colRanges.size(); ++i) {
        seriesXml += SeriesWithVal(EscapeXmlText(colRanges[i]), static_cast<int>(i));
    }
    return Header() +
           "  <c:chart>\r\n" +
           TitleXml(chartTitle) +
           "    <c:view3D><c:rotX val=\"15\"/><c:rotY val=\"20\"/><c:perspective val=\"30\"/></c:view3D>\r\n"
           "    <c:plotArea>\r\n"
           "      <c:layout/>\r\n"
           "      <c:surface3DChart>" +
           wireframeElem +
           "<c:varyColors val=\"0\"/>\r\n" +
           seriesXml +
           "        <c:axId val=\"1\"/><c:axId val=\"2\"/><c:axId val=\"3\"/>"
           "</c:surface3DChart>\r\n" +
           CatAxValAx() +
           SerAx(false) +
           "    </c:plotArea>\r\n" +
           Legend() +
           "  </c:chart>\r\n" +
           Footer();
}

std::string BuildContourStyle(std::string_view rawRange, std::string_view chartTitle)
{
    auto colRanges = SplitMultiColumnDataRange(rawRange);
    if (colRanges.size() == 1) {
        colRanges.push_back(colRanges[0]);
    }
    std::string seriesXml;
    for (std::size_t i = 0; i < colRanges.size(); ++i) {
        seriesXml += SeriesWithVal(EscapeXmlText(colRanges[i]), static_cast<int>(i));
    }
    // Top-down 2D contour view hides the head-on vertical Z valAx (matching native Excel).
    const std::string contourCatValAx =
        "      <c:catAx>"
        "<c:axId val=\"1\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling>"
        "<c:delete val=\"0\"/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/>"
        "</c:catAx>\r\n"
        "      <c:valAx>"
        "<c:axId val=\"2\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling>"
        "<c:delete val=\"1\"/><c:axPos val=\"l\"/><c:crossAx val=\"1\"/>"
        "</c:valAx>\r\n";
    return Header() +
           "  <c:chart>\r\n" +
           TitleXml(chartTitle) +
           "    <c:view3D><c:rotX val=\"90\"/><c:rotY val=\"0\"/><c:rAngAx val=\"0\"/><c:perspective val=\"0\"/></c:view3D>\r\n"
           "    <c:plotArea>\r\n"
           "      <c:layout/>\r\n"
           "      <c:surfaceChart>"
           "<c:wireframe val=\"0\"/>\r\n" +
           seriesXml +
           "        <c:axId val=\"1\"/><c:axId val=\"2\"/><c:axId val=\"3\"/>"
           "</c:surfaceChart>\r\n" +
           contourCatValAx +
           SerAx(false) +
           "    </c:plotArea>\r\n" +
           Legend() +
           "  </c:chart>\r\n" +
           Footer();
}

}  // namespace

bool ChartXmlTemplates::IsSupported(ChartType type) noexcept
{
    switch (type) {
    case ChartType::Column:
    case ChartType::Bar:
    case ChartType::Line:
    case ChartType::Area:
    case ChartType::Pie:
    case ChartType::Doughnut:
    case ChartType::Scatter:
    case ChartType::Bubble:
    case ChartType::Radar:
    case ChartType::Stock:
    case ChartType::Column3D:
    case ChartType::Bar3D:
    case ChartType::Line3D:
    case ChartType::Area3D:
    case ChartType::Pie3D:
    case ChartType::Surface3D:
    case ChartType::SurfaceWireframe3D:
    case ChartType::Contour:
        return true;
    default:
        return false;
    }
}

std::string ChartXmlTemplates::Build(ChartType type, std::string_view dataRange, std::string_view chartTitle)
{
    // Escape formula text once so all <c:f> nodes produce well-formed XML even for sheet names with '&', '<', '>'.
    const std::string escapedRange = EscapeXmlText(dataRange);

    switch (type) {
    case ChartType::Column:
        return BuildWithAxes(chartTitle, BuildBarInner(escapedRange, "col", "clustered"));
    case ChartType::Bar:
        return BuildWithAxes(chartTitle, BuildBarInner(escapedRange, "bar", "clustered"));
    case ChartType::Line:
        return BuildWithAxes(chartTitle, BuildLineInner(escapedRange, "standard"));
    case ChartType::Area:
        return BuildWithAxes(chartTitle, BuildAreaInner(escapedRange, "standard"));
    case ChartType::Pie:
        return BuildPieStyle(escapedRange, chartTitle, "pieChart");
    case ChartType::Doughnut:
        return BuildPieStyle(escapedRange, chartTitle, "doughnutChart", 50);
    case ChartType::Scatter:
        return BuildScatterStyle(escapedRange, chartTitle);
    case ChartType::Bubble:
        return BuildBubbleStyle(escapedRange, chartTitle);
    case ChartType::Radar:
        return BuildRadarStyle(escapedRange, chartTitle);
    case ChartType::Stock:
        return BuildStockStyle(dataRange, chartTitle);
    case ChartType::Column3D:
        return BuildWithAxes3D(chartTitle, BuildBar3DInner(escapedRange, "col", "clustered"));
    case ChartType::Bar3D:
        return BuildWithAxes3D(chartTitle, BuildBar3DInner(escapedRange, "bar", "clustered"));
    case ChartType::Line3D:
        return BuildWithAxes3D(chartTitle, BuildLine3DInner(escapedRange));
    case ChartType::Area3D:
        return BuildWithAxes3D(chartTitle, BuildArea3DInner(escapedRange, "standard"));
    case ChartType::Pie3D:
        return BuildPieStyle(escapedRange, chartTitle, "pie3DChart");
    case ChartType::Surface3D:
        return BuildSurface3DStyle(dataRange, chartTitle, false);
    case ChartType::SurfaceWireframe3D:
        return BuildSurface3DStyle(dataRange, chartTitle, true);
    case ChartType::Contour:
        return BuildContourStyle(dataRange, chartTitle);
    default:
        throw UnsupportedFeatureException(
            std::string("Programmatic chart creation is not supported for chart type '") +
            ChartTypeName(type) +
            "'. This chart type can only be loaded from an existing XLSX file.");
    }
}

}}  // namespace Aspose::Cells_FOSS
