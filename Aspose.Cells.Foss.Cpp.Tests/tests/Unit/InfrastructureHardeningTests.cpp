#include <gtest/gtest.h>

#include "Support/PackageTestSupport.h"
#include "Support/TestSupport.h"

#include "aspose/cells_foss/CellArea.h"
#include "aspose/cells_foss/CellValueType.h"
#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/ConditionalFormattingCollection.h"
#include "aspose/cells_foss/FormatCondition.h"
#include "aspose/cells_foss/FormatConditionCollection.h"
#include "aspose/cells_foss/FormatConditionType.h"
#include "aspose/cells_foss/Hyperlink.h"
#include "aspose/cells_foss/HyperlinkCollection.h"
#include "aspose/cells_foss/InvalidFileFormatException.h"
#include "aspose/cells_foss/OperatorType.h"
#include "aspose/cells_foss/PageSetup.h"
#include "aspose/cells_foss/Style.h"
#include "aspose/cells_foss/Validation.h"
#include "aspose/cells_foss/ValidationCollection.h"
#include "aspose/cells_foss/ValidationType.h"
#include "aspose/cells_foss/Workbook.h"
#include "aspose/cells_foss/Worksheet.h"
#include "aspose/cells_foss/WorksheetCollection.h"
#include "aspose/cells_foss/XmlDocument.h"
#include "aspose/cells_foss/XmlElement.h"
#include "aspose/cells_foss/ZipArchive.h"
#include "aspose/cells_foss/core/CellAddress.h"
#include "aspose/cells_foss/core/InvariantNumber.h"

#include <clocale>
#include <cstdint>
#include <limits>
#include <stdexcept>
#include <string>
#include <string_view>
#include <vector>

namespace {

using namespace Aspose::Cells_FOSS;
using namespace Aspose::Cells_FOSS::Tests;

constexpr std::string_view kRelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
constexpr std::string_view kXdrNs = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
constexpr std::string_view kDrawingNs = "http://schemas.openxmlformats.org/drawingml/2006/main";
constexpr std::string_view kMainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

std::size_t CountOccurrences(std::string_view haystack, std::string_view needle)
{
    if (needle.empty()) {
        return 0;
    }

    std::size_t count = 0;
    std::size_t pos = 0;
    while ((pos = haystack.find(needle, pos)) != std::string_view::npos) {
        ++count;
        pos += needle.size();
    }
    return count;
}

std::uint32_t ComputeCrc32(const std::vector<std::uint8_t>& data)
{
    std::uint32_t crc = 0xFFFFFFFFu;
    for (const auto byte : data) {
        crc ^= byte;
        for (int bit = 0; bit < 8; ++bit) {
            const bool lsb = (crc & 1u) != 0u;
            crc >>= 1;
            if (lsb) {
                crc ^= 0xEDB88320u;
            }
        }
    }
    return ~crc;
}

void AppendUInt16Le(std::vector<std::uint8_t>& out, std::uint16_t value)
{
    out.push_back(static_cast<std::uint8_t>(value & 0xFFu));
    out.push_back(static_cast<std::uint8_t>((value >> 8) & 0xFFu));
}

void AppendUInt32Le(std::vector<std::uint8_t>& out, std::uint32_t value)
{
    out.push_back(static_cast<std::uint8_t>(value & 0xFFu));
    out.push_back(static_cast<std::uint8_t>((value >> 8) & 0xFFu));
    out.push_back(static_cast<std::uint8_t>((value >> 16) & 0xFFu));
    out.push_back(static_cast<std::uint8_t>((value >> 24) & 0xFFu));
}

std::vector<std::uint8_t> BuildSingleEntryZip(std::string_view entryName,
                                              std::uint16_t compressionMethod,
                                              const std::vector<std::uint8_t>& compressedPayload,
                                              std::uint32_t uncompressedSize,
                                              std::uint32_t crc32)
{
    std::vector<std::uint8_t> zip;
    const auto nameLen = static_cast<std::uint16_t>(entryName.size());
    const auto compSize = static_cast<std::uint32_t>(compressedPayload.size());

    // Local File Header
    AppendUInt32Le(zip, 0x04034B50u);
    AppendUInt16Le(zip, 20u);
    AppendUInt16Le(zip, 0u);
    AppendUInt16Le(zip, compressionMethod);
    AppendUInt16Le(zip, 0u);
    AppendUInt16Le(zip, 0u);
    AppendUInt32Le(zip, crc32);
    AppendUInt32Le(zip, compSize);
    AppendUInt32Le(zip, uncompressedSize);
    AppendUInt16Le(zip, nameLen);
    AppendUInt16Le(zip, 0u);
    zip.insert(zip.end(), entryName.begin(), entryName.end());
    zip.insert(zip.end(), compressedPayload.begin(), compressedPayload.end());

    const auto cdOffset = static_cast<std::uint32_t>(zip.size());

    // Central Directory File Header
    AppendUInt32Le(zip, 0x02014B50u);
    AppendUInt16Le(zip, 20u);
    AppendUInt16Le(zip, 20u);
    AppendUInt16Le(zip, 0u);
    AppendUInt16Le(zip, compressionMethod);
    AppendUInt16Le(zip, 0u);
    AppendUInt16Le(zip, 0u);
    AppendUInt32Le(zip, crc32);
    AppendUInt32Le(zip, compSize);
    AppendUInt32Le(zip, uncompressedSize);
    AppendUInt16Le(zip, nameLen);
    AppendUInt16Le(zip, 0u);
    AppendUInt16Le(zip, 0u);
    AppendUInt16Le(zip, 0u);
    AppendUInt16Le(zip, 0u);
    AppendUInt32Le(zip, 0u);
    AppendUInt32Le(zip, 0u);
    zip.insert(zip.end(), entryName.begin(), entryName.end());

    const auto cdSize = static_cast<std::uint32_t>(zip.size()) - cdOffset;

    // End of Central Directory
    AppendUInt32Le(zip, 0x06054B50u);
    AppendUInt16Le(zip, 0u);
    AppendUInt16Le(zip, 0u);
    AppendUInt16Le(zip, 1u);
    AppendUInt16Le(zip, 1u);
    AppendUInt32Le(zip, cdSize);
    AppendUInt32Le(zip, cdOffset);
    AppendUInt16Le(zip, 0u);

    return zip;
}

class DeflateBitWriter final {
public:
    void WriteBitsLsb(std::uint32_t value, int count)
    {
        for (int i = 0; i < count; ++i) {
            PushBit((value >> i) & 1u);
        }
    }

    void WriteBitsMsb(std::uint32_t value, int count)
    {
        for (int i = count - 1; i >= 0; --i) {
            PushBit((value >> i) & 1u);
        }
    }

    std::vector<std::uint8_t> Finish()
    {
        if (_bitPos > 0) {
            _bytes.push_back(_currentByte);
            _currentByte = 0;
            _bitPos = 0;
        }
        return _bytes;
    }

private:
    void PushBit(std::uint32_t bit)
    {
        _currentByte = static_cast<std::uint8_t>(_currentByte | ((bit & 1u) << _bitPos));
        ++_bitPos;
        if (_bitPos == 8) {
            _bytes.push_back(_currentByte);
            _currentByte = 0;
            _bitPos = 0;
        }
    }

    std::vector<std::uint8_t> _bytes;
    std::uint8_t _currentByte = 0;
    int _bitPos = 0;
};

class ScopedCommaNumericLocale final {
public:
    ScopedCommaNumericLocale()
    {
        if (const char* current = std::setlocale(LC_NUMERIC, nullptr)) {
            _savedLocale = current;
        }

        constexpr const char* kCandidates[] = {
            "de_DE.UTF-8",
            "de-DE",
            "German_Germany.1252",
            "fr_FR.UTF-8",
            "fr-FR",
        };
        for (const char* candidate : kCandidates) {
            if (std::setlocale(LC_NUMERIC, candidate) != nullptr) {
                const auto* conv = std::localeconv();
                if (conv != nullptr && conv->decimal_point != nullptr
                    && std::string_view(conv->decimal_point) == ",") {
                    _activated = true;
                    return;
                }
            }
        }

        Restore();
    }

    ~ScopedCommaNumericLocale()
    {
        Restore();
    }

    ScopedCommaNumericLocale(const ScopedCommaNumericLocale&) = delete;
    ScopedCommaNumericLocale& operator=(const ScopedCommaNumericLocale&) = delete;

    bool IsActive() const noexcept { return _activated; }

private:
    void Restore() noexcept
    {
        if (!_savedLocale.empty()) {
            std::setlocale(LC_NUMERIC, _savedLocale.c_str());
        }
    }

    std::string _savedLocale;
    bool _activated = false;
};

}  // namespace

// ============================================================================
// A. XmlElement & XmlDocument
// ============================================================================

TEST(InfrastructureHardeningTests, xml_attribute_lookup_distinguishes_clark_notation_and_bare_fallback)
{
    const std::string xml =
        "<xdr:cNvPr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
        "id=\"12\" r:id=\"rId7\" />";

    auto elem = XmlElement::Parse(xml);
    ASSERT_FALSE(elem.IsNull());

    const auto bareId = elem.GetAttribute("id");
    ASSERT_FALSE(bareId.IsNull());
    EXPECT_EQ("12", bareId.GetValue());

    const auto relId = elem.GetAttribute(XNamespace(kRelNs) + "id");
    ASSERT_FALSE(relId.IsNull());
    EXPECT_EQ("rId7", relId.GetValue());

    EXPECT_TRUE(elem.GetAttribute("{http://example.com/unrelated}id").IsNull());

    // Removing the namespaced attribute must leave the bare attribute intact.
    EXPECT_TRUE(elem.RemoveAttribute(XNamespace(kRelNs) + "id"));
    EXPECT_FALSE(elem.RemoveAttribute(XNamespace(kRelNs) + "id"));
    EXPECT_TRUE(elem.GetAttribute(XNamespace(kRelNs) + "id").IsNull());
    ASSERT_FALSE(elem.GetAttribute("id").IsNull());
    EXPECT_EQ("12", elem.GetAttribute("id").GetValue());

    // When no bare attribute exists, bare lookup falls back to matching {uri}local.
    const std::string blipXml =
        "<a:blip xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
        "r:embed=\"rId3\" r:id=\"rId9\" />";
    const auto blip = XmlElement::Parse(blipXml);
    ASSERT_FALSE(blip.GetAttribute("id").IsNull());
    EXPECT_EQ("rId9", blip.GetAttribute("id").GetValue());
    ASSERT_FALSE(blip.GetAttribute("embed").IsNull());
    EXPECT_EQ("rId3", blip.GetAttribute("embed").GetValue());
    ASSERT_FALSE(blip.GetAttribute(XNamespace(kRelNs) + "embed").IsNull());
    EXPECT_EQ("rId3", blip.GetAttribute(XNamespace(kRelNs) + "embed").GetValue());
}

TEST(InfrastructureHardeningTests, xml_element_mutation_helpers_manage_name_attributes_and_children)
{
    auto textOnly = XmlElement::Parse("<t>plain text</t>");
    EXPECT_FALSE(textOnly.HasChildElements());

    auto root = XmlElement::MakeElement("initial");
    root.SetName("{http://example.com/ns}renamed");
    EXPECT_EQ("{http://example.com/ns}renamed", root.GetName());

    root.SetAttribute("code", "A1");
    EXPECT_EQ("A1", root.GetAttribute("code").GetValue());
    EXPECT_TRUE(root.RemoveAttribute("code"));
    EXPECT_FALSE(root.RemoveAttribute("code"));
    EXPECT_TRUE(root.GetAttribute("code").IsNull());

    auto firstChild = XmlElement::MakeElement("first");
    auto secondChild = XmlElement::MakeElement("second");
    root.AddChild(firstChild);
    root.AddChild(secondChild);
    EXPECT_TRUE(root.HasChildElements());

    EXPECT_TRUE(root.RemoveChild(firstChild));
    EXPECT_FALSE(root.RemoveChild(firstChild));
    EXPECT_TRUE(root.HasChildElements());
    ASSERT_EQ(1u, root.GetChildNodes().size());
    EXPECT_EQ("second", root.GetChildNodes()[0].GetName());

    root.ClearChildren();
    EXPECT_FALSE(root.HasChildElements());
    EXPECT_TRUE(root.GetChildNodes().empty());
}

TEST(InfrastructureHardeningTests, xml_element_to_xml_string_emits_self_contained_fragment_and_parse_handles_bom)
{
    const std::string drawingXml =
        "<xdr:wsDr "
        "xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
        "<xdr:twoCellAnchor>"
        "<xdr:pic><xdr:blipFill><a:blip r:embed=\"rId1\" /></xdr:blipFill></xdr:pic>"
        "</xdr:twoCellAnchor>"
        "</xdr:wsDr>";

    const auto doc = XmlDocument::Load(StringToBytes(drawingXml));
    const auto anchor = doc.GetRoot().GetElement(XNamespace(kXdrNs) + "twoCellAnchor");
    ASSERT_FALSE(anchor.IsNull());

    const auto fragment = anchor.ToXmlString();
    EXPECT_FALSE(Contains(fragment, "<?xml"));

    // Fragment must carry ancestor namespace declarations so standalone re-parsing preserves Clark names.
    const auto reparsed = XmlElement::Parse(fragment);
    EXPECT_EQ(XNamespace(kXdrNs) + "twoCellAnchor", reparsed.GetName());
    const auto pic = reparsed.GetElement(XNamespace(kXdrNs) + "pic");
    ASSERT_FALSE(pic.IsNull());
    const auto blipFill = pic.GetElement(XNamespace(kXdrNs) + "blipFill");
    ASSERT_FALSE(blipFill.IsNull());
    const auto blip = blipFill.GetElement(XNamespace(kDrawingNs) + "blip");
    ASSERT_FALSE(blip.IsNull());
    ASSERT_FALSE(blip.GetAttribute(XNamespace(kRelNs) + "embed").IsNull());
    EXPECT_EQ("rId1", blip.GetAttribute(XNamespace(kRelNs) + "embed").GetValue());

    const std::string bomFragment = "\xEF\xBB\xBF<item key=\"ok\">value</item>";
    const auto parsedBom = XmlElement::Parse(bomFragment);
    EXPECT_EQ("item", parsedBom.GetName());
    EXPECT_EQ("ok", parsedBom.GetAttribute("key").GetValue());
    EXPECT_EQ("value", parsedBom.GetValue());
}

TEST(InfrastructureHardeningTests, xml_document_roundtrips_bom_cdata_xml_space_and_multiline_attributes)
{
    // UTF-8 BOM + CDATA + following sibling element
    const std::string cdataXml = "\xEF\xBB\xBF<root><a><![CDATA[x < y & z]]></a><b>after</b></root>";
    const auto cdataDoc = XmlDocument::Load(StringToBytes(cdataXml));
    ASSERT_FALSE(cdataDoc.GetRoot().IsNull());
    EXPECT_EQ("x < y & z", cdataDoc.GetRoot().GetElement("a").GetValue());
    EXPECT_EQ("after", cdataDoc.GetRoot().GetElement("b").GetValue());

    const auto cdataRoundtrip = XmlDocument::Load(cdataDoc.SaveToUtf8());
    EXPECT_EQ("x < y & z", cdataRoundtrip.GetRoot().GetElement("a").GetValue());
    EXPECT_EQ("after", cdataRoundtrip.GetRoot().GetElement("b").GetValue());

    // xml:space="preserve" without invalid xmlns:xml (both parsed and programmatically constructed)
    const std::string spaceXml = "<t xml:space=\"preserve\">  keep spaces  </t>";
    const auto spaceDoc = XmlDocument::Load(StringToBytes(spaceXml));
    const auto spaceSaved = BytesToString(spaceDoc.SaveToUtf8());
    EXPECT_TRUE(Contains(spaceSaved, "xml:space=\"preserve\""));
    EXPECT_FALSE(Contains(spaceSaved, "xmlns:xml"));

    auto constructedSpace = XmlElement::MakeElement("t");
    constructedSpace.SetAttribute(XNamespace::Xml + "space", "preserve");
    const auto constructedSpaceSaved = BytesToString(XmlDocument::Build(constructedSpace).SaveToUtf8());
    EXPECT_TRUE(Contains(constructedSpaceSaved, "xml:space=\"preserve\""));
    EXPECT_FALSE(Contains(constructedSpaceSaved, "xmlns:xml"));

    const auto spaceReloaded = XmlDocument::Load(StringToBytes(spaceSaved));
    ASSERT_FALSE(spaceReloaded.GetRoot().GetAttribute(XNamespace::Xml + "space").IsNull());
    EXPECT_EQ("preserve", spaceReloaded.GetRoot().GetAttribute(XNamespace::Xml + "space").GetValue());
    EXPECT_EQ("  keep spaces  ", spaceReloaded.GetRoot().GetValue());

    // Multiline and tab characters inside attribute values must be escaped and round-trip verbatim.
    const std::string multilineValue = "line1\r\nline2\nline3\tend";
    auto attrRoot = XmlElement::MakeElement("note");
    attrRoot.SetAttribute("text", multilineValue);
    const auto attrSaved = BytesToString(XmlDocument::Build(attrRoot).SaveToUtf8());
    const auto quoteStart = attrSaved.find("text=\"");
    ASSERT_NE(std::string::npos, quoteStart);
    const auto valueStart = quoteStart + 6;
    const auto quoteEnd = attrSaved.find('"', valueStart);
    ASSERT_NE(std::string::npos, quoteEnd);
    const auto rawAttr = std::string_view(attrSaved).substr(valueStart, quoteEnd - valueStart);
    EXPECT_EQ(std::string_view::npos, rawAttr.find('\r'));
    EXPECT_EQ(std::string_view::npos, rawAttr.find('\n'));
    EXPECT_EQ(std::string_view::npos, rawAttr.find('\t'));

    const auto attrReloaded = XmlDocument::Load(StringToBytes(attrSaved));
    ASSERT_FALSE(attrReloaded.GetRoot().GetAttribute("text").IsNull());
    EXPECT_EQ(multilineValue, attrReloaded.GetRoot().GetAttribute("text").GetValue());
}

TEST(InfrastructureHardeningTests, xml_document_resave_never_duplicates_xmlns_declarations)
{
    const std::string defaultNsXml =
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
        "<sheetData />"
        "</worksheet>";

    const auto firstDefaultBytes = XmlDocument::Load(StringToBytes(defaultNsXml)).SaveToUtf8();
    const auto secondDefaultBytes = XmlDocument::Load(firstDefaultBytes).SaveToUtf8();
    const auto secondDefaultText = BytesToString(secondDefaultBytes);
    EXPECT_EQ(1u, CountOccurrences(secondDefaultText, "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\""));
    EXPECT_EQ(XNamespace(kMainNs) + "worksheet", XmlDocument::Load(secondDefaultBytes).GetRoot().GetName());

    const std::string prefixedNsXml =
        "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">"
        "<xdr:oneCellAnchor><a:ext cx=\"100\" cy=\"200\" /></xdr:oneCellAnchor>"
        "</xdr:wsDr>";

    const auto firstPrefixedBytes = XmlDocument::Load(StringToBytes(prefixedNsXml)).SaveToUtf8();
    const auto secondPrefixedBytes = XmlDocument::Load(firstPrefixedBytes).SaveToUtf8();
    const auto secondPrefixedText = BytesToString(secondPrefixedBytes);
    EXPECT_EQ(1u, CountOccurrences(secondPrefixedText, "xmlns:xdr="));
    EXPECT_EQ(1u, CountOccurrences(secondPrefixedText, "xmlns:a="));

    const auto reloadedPrefixed = XmlDocument::Load(secondPrefixedBytes).GetRoot();
    EXPECT_EQ(XNamespace(kXdrNs) + "wsDr", reloadedPrefixed.GetName());
    const auto ext = reloadedPrefixed
        .GetElement(XNamespace(kXdrNs) + "oneCellAnchor")
        .GetElement(XNamespace(kDrawingNs) + "ext");
    ASSERT_FALSE(ext.IsNull());
    EXPECT_EQ("100", ext.GetAttribute("cx").GetValue());
}

TEST(InfrastructureHardeningTests, xml_parser_rejects_malformed_markup_and_excessive_nesting_depth)
{
    EXPECT_THROW(XmlDocument::Load(StringToBytes("<a></b>")), std::runtime_error);
    EXPECT_THROW(XmlDocument::Load(StringToBytes("<a><b></a>")), std::runtime_error);
    EXPECT_THROW(XmlDocument::Load(StringToBytes("<a><b>")), std::runtime_error);
    EXPECT_THROW(XmlElement::Parse("<a></b>"), std::runtime_error);
    EXPECT_THROW(XmlElement::Parse("<a><b>"), std::runtime_error);
    EXPECT_THROW(XmlElement::Parse(""), std::runtime_error);

    auto buildNested = [](int depth) {
        std::string xml;
        xml.reserve(static_cast<std::size_t>(depth) * 7u);
        for (int i = 0; i < depth; ++i) {
            xml += "<n>";
        }
        for (int i = 0; i < depth; ++i) {
            xml += "</n>";
        }
        return xml;
    };

    // Moderate nesting succeeds; nesting deeper than 256 is rejected.
    EXPECT_NO_THROW(static_cast<void>(XmlDocument::Load(StringToBytes(buildNested(32)))));
    const auto deepXml = buildNested(300);
    EXPECT_THROW(XmlDocument::Load(StringToBytes(deepXml)), std::runtime_error);
    EXPECT_THROW(XmlElement::Parse(deepXml), std::runtime_error);
}

// ============================================================================
// B. ZipArchive
// ============================================================================

TEST(InfrastructureHardeningTests, zip_archive_lookup_is_case_insensitive_and_entry_names_are_sorted)
{
    ZipArchive archive;
    archive.AddEntry("xl/worksheets/sheet1.xml", StringToBytes("<worksheet />"));
    archive.AddEntry("xl/media/Image1.PNG", {0x89u, 0x50u, 0x4Eu, 0x47u});
    archive.AddEntry("[Content_Types].xml", StringToBytes("<Types />"));

    const std::vector<std::string> expectedNames = {
        "[Content_Types].xml",
        "xl/media/Image1.PNG",
        "xl/worksheets/sheet1.xml",
    };
    EXPECT_EQ(expectedNames, archive.GetEntryNames());
    EXPECT_TRUE(archive.HasEntry("xl/media/Image1.PNG"));
    EXPECT_TRUE(archive.HasEntry("xl/media/image1.png"));
    EXPECT_TRUE(archive.HasEntry("/XL/MEDIA/IMAGE1.png"));
    EXPECT_FALSE(archive.HasEntry("xl/media/missing.png"));

    const auto lowerEntry = archive.GetEntry("xl/media/image1.png");
    ASSERT_FALSE(lowerEntry.IsNull());
    EXPECT_EQ((std::vector<std::uint8_t>{0x89u, 0x50u, 0x4Eu, 0x47u}), lowerEntry.Open());

    const auto upperSlashEntry = archive.GetEntry("/XL/MEDIA/IMAGE1.png");
    ASSERT_FALSE(upperSlashEntry.IsNull());
    EXPECT_EQ((std::vector<std::uint8_t>{0x89u, 0x50u, 0x4Eu, 0x47u}), upperSlashEntry.Open());

    // Preserved casing and case-insensitive lookup survive ZIP serialization.
    const auto reloaded = ZipArchive::FromZipBytes(archive.ToZipBytes());
    EXPECT_EQ(expectedNames, reloaded.GetEntryNames());
    EXPECT_TRUE(reloaded.HasEntry("/XL/MEDIA/IMAGE1.png"));
    ASSERT_FALSE(reloaded.GetEntry("xl/media/image1.png").IsNull());
    EXPECT_EQ((std::vector<std::uint8_t>{0x89u, 0x50u, 0x4Eu, 0x47u}),
              reloaded.GetEntry("xl/media/image1.png").Open());
}

TEST(InfrastructureHardeningTests, zip_archive_rejects_oversubscribed_huffman_tables)
{
    // Sanity-check the synthetic DEFLATE ZIP builder with a valid fixed-Huffman entry ("A").
    {
        DeflateBitWriter validWriter;
        validWriter.WriteBitsLsb(1u, 1);         // BFINAL = 1
        validWriter.WriteBitsLsb(1u, 2);         // BTYPE = 01 (fixed Huffman)
        validWriter.WriteBitsMsb(48u + 'A', 8);  // Literal 'A' (65)
        validWriter.WriteBitsMsb(0u, 7);         // End-of-block (256)
        const auto validZip = BuildSingleEntryZip(
            "ok.txt", 8u, validWriter.Finish(), 1u, ComputeCrc32({'A'}));
        const auto archive = ZipArchive::FromZipBytes(validZip);
        ASSERT_TRUE(archive.HasEntry("ok.txt"));
        EXPECT_EQ("A", BytesToString(archive.GetEntry("ok.txt").Open()));
    }

    // 1. Over-subscribed code-length Huffman table (4 symbols all with bit length 1; max at length 1 is 2).
    {
        DeflateBitWriter writer;
        writer.WriteBitsLsb(1u, 1);  // BFINAL = 1
        writer.WriteBitsLsb(2u, 2);  // BTYPE = 10 (dynamic Huffman)
        writer.WriteBitsLsb(0u, 5);  // HLIT = 0 (257 lit/len codes)
        writer.WriteBitsLsb(0u, 5);  // HDIST = 0 (1 distance code)
        writer.WriteBitsLsb(0u, 4);  // HCLEN = 0 (4 code-length codes: 16, 17, 18, 0)
        for (int i = 0; i < 4; ++i) {
            writer.WriteBitsLsb(1u, 3);  // Kraft sum = 4 * 2^-1 = 2.0 > 1.0
        }
        writer.WriteBitsLsb(0u, 16);  // Pad so rejection is not caused by truncation
        const auto zip = BuildSingleEntryZip("bad_cl.bin", 8u, writer.Finish(), 1u, ComputeCrc32({'A'}));
        EXPECT_THROW(ZipArchive::FromZipBytes(zip), std::runtime_error);
        EXPECT_THROW(static_cast<void>(Workbook(zip)), InvalidFileFormatException);
    }

    // 2. Valid 2-symbol code-length tree leading to an over-subscribed literal/length table (257 codes of len 1).
    {
        DeflateBitWriter writer;
        writer.WriteBitsLsb(1u, 1);   // BFINAL = 1
        writer.WriteBitsLsb(2u, 2);   // BTYPE = 10 (dynamic Huffman)
        writer.WriteBitsLsb(0u, 5);   // HLIT = 0 (257 lit/len codes)
        writer.WriteBitsLsb(0u, 5);   // HDIST = 0 (1 distance code)
        writer.WriteBitsLsb(15u, 4);  // HCLEN = 15 (all 19 code-length codes)
        // RFC 1951 code-length order: 16,17,18,0,8,7,9,6,10,5,11,4,12,3,13,2,14,1,15
        // Assign length 1 to symbols 0 (index 3, code 0) and 1 (index 17, code 1).
        for (int i = 0; i < 19; ++i) {
            writer.WriteBitsLsb((i == 3 || i == 17) ? 1u : 0u, 3);
        }
        for (int i = 0; i < 258; ++i) {
            writer.WriteBitsLsb(1u, 1);  // Every lit/len and dist symbol gets code length 1
        }
        writer.WriteBitsLsb(0u, 16);
        const auto zip = BuildSingleEntryZip("bad_litlen.bin", 8u, writer.Finish(), 1u, ComputeCrc32({'A'}));
        EXPECT_THROW(ZipArchive::FromZipBytes(zip), std::runtime_error);
        EXPECT_THROW(static_cast<void>(Workbook(zip)), InvalidFileFormatException);
    }
}

TEST(InfrastructureHardeningTests, zip_archive_rejects_out_of_bounds_deflate_backreference_distance)
{
    DeflateBitWriter writer;
    writer.WriteBitsLsb(1u, 1);    // BFINAL = 1
    writer.WriteBitsLsb(1u, 2);    // BTYPE = 01 (fixed Huffman)
    writer.WriteBitsMsb(1u, 7);    // Length symbol 257 (copy length 3) at output offset 0
    writer.WriteBitsMsb(4u, 5);    // Fixed distance code 4 (base distance 5, 1 extra bit)
    writer.WriteBitsLsb(0u, 1);    // Distance = 5 > output.size() (0)
    writer.WriteBitsMsb(0u, 7);    // End-of-block (256)

    const auto zip = BuildSingleEntryZip("bad_dist.bin", 8u, writer.Finish(), 3u, ComputeCrc32({0, 0, 0}));
    EXPECT_THROW(ZipArchive::FromZipBytes(zip), std::runtime_error);
    EXPECT_THROW(static_cast<void>(Workbook(zip)), InvalidFileFormatException);
}

TEST(InfrastructureHardeningTests, zip_archive_rejects_crc_size_mismatch_and_truncated_entries)
{
    // Mismatched CRC-32 on STORED entry
    {
        const auto payload = StringToBytes("hello");
        const auto badCrc = ComputeCrc32(payload) ^ 0xFFFFFFFFu;
        const auto zip = BuildSingleEntryZip("bad_crc.txt", 0u, payload, static_cast<std::uint32_t>(payload.size()), badCrc);
        EXPECT_THROW(ZipArchive::FromZipBytes(zip), std::runtime_error);
        EXPECT_THROW(static_cast<void>(Workbook(zip)), InvalidFileFormatException);
    }

    // Mismatched uncompressedSize on valid DEFLATE stream ("A" is 1 byte, header claims 10)
    {
        DeflateBitWriter writer;
        writer.WriteBitsLsb(1u, 1);
        writer.WriteBitsLsb(1u, 2);
        writer.WriteBitsMsb(48u + 'A', 8);
        writer.WriteBitsMsb(0u, 7);
        const auto zip = BuildSingleEntryZip("bad_size.txt", 8u, writer.Finish(), 10u, ComputeCrc32({'A'}));
        EXPECT_THROW(ZipArchive::FromZipBytes(zip), std::runtime_error);
    }

    // Truncated DEFLATE payload
    {
        DeflateBitWriter writer;
        writer.WriteBitsLsb(1u, 1);
        writer.WriteBitsLsb(1u, 2);
        writer.WriteBitsMsb(48u + 'A', 8);
        // Deliberately omit end-of-block symbol
        const auto zip = BuildSingleEntryZip("truncated.txt", 8u, writer.Finish(), 1u, ComputeCrc32({'A'}));
        EXPECT_THROW(ZipArchive::FromZipBytes(zip), std::runtime_error);
    }
}

// ============================================================================
// C. Locale-Invariant Numbers & CellAddress
// ============================================================================

TEST(InfrastructureHardeningTests, invariant_number_formats_and_parses_reliably)
{
    using namespace Aspose::Cells_FOSS::Core::InvariantNumber;

    EXPECT_EQ("11.125", FormatDoubleFixedTrimmed(11.125, 4));
    EXPECT_EQ("10000", FormatDoubleFixedTrimmed(10000.0, 4));
    EXPECT_EQ("108", FormatDoubleFixedTrimmed(144 * 0.75, 2));
    EXPECT_EQ("59.25", FormatDoubleFixedTrimmed(79 * 0.75, 2));
    EXPECT_EQ("0", FormatDoubleFixedTrimmed(-0.0, 2));
    EXPECT_EQ("0", FormatDoubleFixedTrimmed(0.0, 2));
    EXPECT_EQ("-12.5", FormatDoubleFixedTrimmed(-12.50, 2));

    double d = 0.0;
    EXPECT_TRUE(TryParseDouble("11.125", d));
    EXPECT_DOUBLE_EQ(11.125, d);
    EXPECT_TRUE(TryParseDouble("-0.75", d));
    EXPECT_DOUBLE_EQ(-0.75, d);
    EXPECT_FALSE(TryParseDouble("11,125", d));
    EXPECT_FALSE(TryParseDouble("12abc", d));
    EXPECT_FALSE(TryParseDouble("", d));

    for (const double value : {0.1, 11.125, -42.625, 1.0 / 3.0, 1e-10, 1e20}) {
        const auto formatted = FormatDoubleRoundTrip(value);
        double parsed = 0.0;
        ASSERT_TRUE(TryParseDouble(formatted, parsed)) << formatted;
        EXPECT_DOUBLE_EQ(value, parsed);
    }

    int i = 0;
    EXPECT_TRUE(TryParseInt("-2147483648", i));
    EXPECT_EQ(std::numeric_limits<int>::min(), i);
    EXPECT_TRUE(TryParseInt("2147483647", i));
    EXPECT_EQ(std::numeric_limits<int>::max(), i);
    EXPECT_FALSE(TryParseInt("4294967297", i));
    EXPECT_FALSE(TryParseInt("12x", i));

    std::int64_t i64 = 0;
    EXPECT_TRUE(TryParseInt64("9223372036854775807", i64));
    EXPECT_EQ(std::numeric_limits<std::int64_t>::max(), i64);
    EXPECT_TRUE(TryParseInt64("-9223372036854775808", i64));
    EXPECT_EQ(std::numeric_limits<std::int64_t>::min(), i64);
    EXPECT_FALSE(TryParseInt64("999999999999999999999999", i64));
}

TEST(InfrastructureHardeningTests, workbook_save_and_reload_are_invariant_under_comma_decimal_c_locale)
{
    ScopedCommaNumericLocale commaLocale;
    if (!commaLocale.IsActive()) {
        GTEST_SKIP() << "No comma-decimal C numeric locale installed on this host.";
    }

    EXPECT_EQ("11.125", Core::InvariantNumber::FormatDoubleFixedTrimmed(11.125, 4));
    double parsed = 0.0;
    EXPECT_TRUE(Core::InvariantNumber::TryParseDouble("11.5", parsed));
    EXPECT_DOUBLE_EQ(11.5, parsed);
    EXPECT_FALSE(Core::InvariantNumber::TryParseDouble("11,5", parsed));

    TempDir temp("hardening-comma-locale");
    const auto path = temp.Path("comma-locale.xlsx");

    Workbook workbook;
    auto& sheet = workbook.GetWorksheets()[0];
    auto cell = sheet.GetCells()["A1"];
    cell.PutValue(12.75);
    auto style = cell.GetStyle();
    auto font = style.GetFont();
    font.SetSize(11.5);
    style.SetFont(font);
    cell.SetStyle(style);

    sheet.GetCells().GetRows()[0].SetHeight(18.75);
    sheet.GetCells().GetColumns()[0].SetWidth(14.25);
    sheet.GetPageSetup().SetLeftMarginInch(0.75);
    workbook.Save(path.string());

    const auto stylesXml = Package::ReadEntryText(path, "xl/styles.xml");
    const auto sheetXml = Package::ReadEntryText(path, "xl/worksheets/sheet1.xml");
    EXPECT_TRUE(Contains(stylesXml, "val=\"11.5\""));
    EXPECT_FALSE(Contains(stylesXml, "val=\"11,5\""));
    EXPECT_TRUE(Contains(sheetXml, "ht=\"18.75\""));
    EXPECT_TRUE(Contains(sheetXml, "width=\"14.25\""));
    EXPECT_TRUE(Contains(sheetXml, "left=\"0.75\""));
    EXPECT_TRUE(Contains(sheetXml, "<v>12.75</v>"));
    EXPECT_FALSE(Contains(sheetXml, "18,75"));
    EXPECT_FALSE(Contains(sheetXml, "14,25"));
    EXPECT_FALSE(Contains(sheetXml, "0,75"));
    EXPECT_FALSE(Contains(sheetXml, "12,75"));

    Workbook reloaded(path.string());
    auto& reloadedSheet = reloaded.GetWorksheets()[0];
    EXPECT_DOUBLE_EQ(12.75, reloadedSheet.GetCells()["A1"].GetValue().AsDouble());
    EXPECT_DOUBLE_EQ(11.5, reloadedSheet.GetCells()["A1"].GetStyle().GetFont().GetSize());
    EXPECT_DOUBLE_EQ(18.75, reloadedSheet.GetCells().GetRows()[0].GetHeight().value_or(0.0));
    EXPECT_DOUBLE_EQ(14.25, reloadedSheet.GetCells().GetColumns()[0].GetWidth().value_or(0.0));
    EXPECT_DOUBLE_EQ(0.75, reloadedSheet.GetPageSetup().GetLeftMarginInch());
}

TEST(InfrastructureHardeningTests, cell_address_parse_enforces_excel_bounds_and_rejects_overflow)
{
    const auto maxAddr = Core::CellAddress::Parse("XFD1048576");
    EXPECT_EQ(1048575, maxAddr.GetRowIndex());
    EXPECT_EQ(16383, maxAddr.GetColumnIndex());

    EXPECT_THROW(Core::CellAddress::Parse("XFE1"), std::invalid_argument);
    EXPECT_THROW(Core::CellAddress::Parse("A1048577"), std::invalid_argument);
    EXPECT_THROW(Core::CellAddress::Parse("A0"), std::invalid_argument);
    EXPECT_THROW(Core::CellAddress::Parse("A4294967297"), std::invalid_argument);
    EXPECT_THROW(Core::CellAddress::Parse("ZZZZZZZZ1"), std::invalid_argument);

    Workbook wb;
    auto& cells = wb.GetWorksheets()[0].GetCells();
    EXPECT_THROW(static_cast<void>(cells["A4294967297"]), CellsException);
    EXPECT_THROW(static_cast<void>(cells["XFE1"]), CellsException);
    EXPECT_THROW(static_cast<void>(cells["A1048577"]), CellsException);
}

// ============================================================================
// D. Collection & Facade Lifetime Safety
// ============================================================================

TEST(InfrastructureHardeningTests, worksheet_removal_validates_bounds_and_preserves_surviving_handles)
{
    Workbook wb;
    EXPECT_THROW(wb.GetWorksheets().RemoveAt(-1), CellsException);
    EXPECT_THROW(wb.GetWorksheets().RemoveAt(99), CellsException);

    wb.GetWorksheets().Add("Sheet2");
    wb.GetWorksheets().Add("Sheet3");

    Worksheet& s2 = wb.GetWorksheets()[1];
    Cell c2 = s2.GetCells()["B2"];
    c2.PutValue("before");

    wb.GetWorksheets().RemoveAt(0);

    ASSERT_EQ(2, wb.GetWorksheets().GetCount());
    EXPECT_EQ("Sheet2", s2.GetName());
    EXPECT_EQ("before", c2.GetStringValue());

    c2.PutValue("after");
    s2.GetCells()["C3"].PutValue(77);

    EXPECT_EQ("Sheet2", wb.GetWorksheets()[0].GetName());
    EXPECT_EQ("after", wb.GetWorksheets()[0].GetCells()["B2"].GetStringValue());
    EXPECT_EQ(77, wb.GetWorksheets()[0].GetCells()["C3"].GetValue().AsInteger());
    EXPECT_EQ("Sheet3", wb.GetWorksheets()[1].GetName());
    EXPECT_EQ(CellValueType::Blank, wb.GetWorksheets()[1].GetCells()["B2"].GetType());
}

TEST(InfrastructureHardeningTests, hyperlink_handles_survive_reallocation_and_delete_is_idempotent)
{
    Workbook wb;
    auto& sheet = wb.GetWorksheets()[0];

    sheet.GetHyperlinks().Add(0, 0, 1, 1, "https://example.com/0");
    sheet.GetHyperlinks().Add(1, 0, 1, 1, "https://example.com/1");
    auto h0 = sheet.GetHyperlinks()[0];
    auto h1 = sheet.GetHyperlinks()[1];

    for (int i = 0; i < 32; ++i) {
        sheet.GetHyperlinks().Add(2 + i, 0, 1, 1, "https://example.com/extra/" + std::to_string(i));
    }
    ASSERT_EQ(34, sheet.GetHyperlinks().GetCount());

    EXPECT_EQ("https://example.com/0", h0.GetAddress());
    EXPECT_EQ("https://example.com/1", h1.GetAddress());

    h0.SetAddress("https://example.com/zero");
    h1.SetAddress("https://example.com/one");
    EXPECT_EQ("https://example.com/zero", sheet.GetHyperlinks()[0].GetAddress());
    EXPECT_EQ("https://example.com/one", sheet.GetHyperlinks()[1].GetAddress());

    // Repeated Delete() on the same handle must erase only that hyperlink, never shifting onto h1.
    h0.Delete();
    h0.Delete();

    ASSERT_EQ(33, sheet.GetHyperlinks().GetCount());
    EXPECT_EQ("A2", h1.GetArea());
    EXPECT_EQ("https://example.com/one", h1.GetAddress());
    h1.SetScreenTip("surviving-tip");
    EXPECT_EQ("A2", sheet.GetHyperlinks()[0].GetArea());
    EXPECT_EQ("https://example.com/one", sheet.GetHyperlinks()[0].GetAddress());
    EXPECT_EQ("surviving-tip", sheet.GetHyperlinks()[0].GetScreenTip());
}

TEST(InfrastructureHardeningTests, validation_handles_survive_reallocation_and_adjacent_removal)
{
    Workbook wb;
    auto& sheet = wb.GetWorksheets()[0];

    const auto idx0 = sheet.GetValidations().Add(CellArea::CreateCellArea("A1", "A1"));
    const auto idx1 = sheet.GetValidations().Add(CellArea::CreateCellArea("B1", "B1"));
    auto v0 = sheet.GetValidations()[idx0];
    auto v1 = sheet.GetValidations()[idx1];
    v0.SetType(ValidationType::List);
    v0.SetFormula1("\"One\"");
    v1.SetType(ValidationType::List);
    v1.SetFormula1("\"Two\"");

    for (int i = 0; i < 32; ++i) {
        const auto area = CellArea::CreateCellArea(1 + i, 0, 1 + i, 0);
        auto extra = sheet.GetValidations()[sheet.GetValidations().Add(area)];
        extra.SetType(ValidationType::List);
        extra.SetFormula1("\"Extra" + std::to_string(i) + "\"");
    }
    ASSERT_EQ(34, sheet.GetValidations().GetCount());

    EXPECT_EQ("\"One\"", v0.GetFormula1());
    EXPECT_EQ("\"Two\"", v1.GetFormula1());

    // Erase v0 from the collection, then mutate surviving handle v1.
    sheet.GetValidations().RemoveArea(CellArea::CreateCellArea("A1", "A1"));
    ASSERT_EQ(33, sheet.GetValidations().GetCount());

    v1.SetFormula1("\"TwoUpdated\"");

    EXPECT_EQ("\"TwoUpdated\"", v1.GetFormula1());
    const auto b1Validation = sheet.GetValidations().GetValidationInCell(0, 1);
    ASSERT_TRUE(b1Validation.has_value());
    EXPECT_EQ("\"TwoUpdated\"", b1Validation->GetFormula1());

    // Adjacent validation at A2 must remain untouched.
    const auto a2Validation = sheet.GetValidations().GetValidationInCell(1, 0);
    ASSERT_TRUE(a2Validation.has_value());
    EXPECT_EQ("\"Extra0\"", a2Validation->GetFormula1());
}

TEST(InfrastructureHardeningTests, conditional_formatting_and_condition_handles_survive_reallocation_and_removal)
{
    Workbook wb;
    auto& sheet = wb.GetWorksheets()[0];

    auto cf0 = sheet.GetConditionalFormattings()[sheet.GetConditionalFormattings().Add()];
    cf0.AddArea(CellArea::CreateCellArea("A1", "A1"));
    auto c0 = cf0[cf0.AddCondition(FormatConditionType::Expression, OperatorType::None, "A1>0", "")];
    auto c1 = cf0[cf0.AddCondition(FormatConditionType::Expression, OperatorType::None, "A1>10", "")];

    auto cf1 = sheet.GetConditionalFormattings()[sheet.GetConditionalFormattings().Add()];
    cf1.AddArea(CellArea::CreateCellArea("B1", "B1"));
    auto cf1Rule = cf1[cf1.AddCondition(FormatConditionType::Expression, OperatorType::None, "B1>0", "")];

    // Force reallocation of both the outer ConditionalFormatting vector and cf0's inner conditions vector.
    for (int i = 0; i < 32; ++i) {
        auto extraCf = sheet.GetConditionalFormattings()[sheet.GetConditionalFormattings().Add()];
        extraCf.AddArea(CellArea::CreateCellArea(1 + i, 2, 1 + i, 2));
        extraCf.AddCondition(FormatConditionType::Expression, OperatorType::None, "C1>" + std::to_string(i), "");

        cf0.AddCondition(FormatConditionType::Expression, OperatorType::None, "A1>" + std::to_string(1000 + i), "");
    }
    ASSERT_EQ(34, sheet.GetConditionalFormattings().GetCount());
    ASSERT_EQ(34, cf0.GetCount());

    EXPECT_EQ("A1>0", c0.GetFormula1());
    EXPECT_EQ("A1>10", c1.GetFormula1());
    EXPECT_EQ("B1>0", cf1Rule.GetFormula1());

    // Remove first condition in cf0, then mutate surviving handles.
    cf0.RemoveCondition(0);
    ASSERT_EQ(33, cf0.GetCount());

    c1.SetFormula1("A1>100");
    cf1Rule.SetFormula1("B1>200");
    cf1.AddArea(CellArea::CreateCellArea("B2", "B2"));

    EXPECT_EQ("A1>100", cf0[0].GetFormula1());
    EXPECT_EQ("A1>1000", cf0[1].GetFormula1());
    EXPECT_EQ(2, sheet.GetConditionalFormattings()[1].GetRangeCount());
    EXPECT_EQ("B1>200", sheet.GetConditionalFormattings()[1][0].GetFormula1());
}
