#include "aspose/cells_foss/ZipArchive.h"

#include <algorithm>
#include <array>
#include <cstring>
#include <stdexcept>
#include <utility>

namespace Aspose {
namespace Cells_FOSS {

namespace {

constexpr size_t kMaxEntryUncompressedSize = 256ULL * 1024 * 1024;    // 256 MB
constexpr uint64_t kMaxTotalUncompressedSize = 1024ULL * 1024 * 1024; // 1 GB
constexpr uint16_t kUtf8FilenameFlag = 0x0800u;

std::string NormalizeUri(std::string_view uri)
{
    std::string result;
    result.reserve(uri.size());
    bool skippedLeadingSlash = false;
    for (size_t i = 0; i < uri.size(); ++i) {
        char c = uri[i];
        if (c == '\\') {
            c = '/';
        }
        if (!skippedLeadingSlash && c == '/') {
            continue;
        }
        skippedLeadingSlash = true;
        result.push_back(c);
    }
    return result;
}

std::string ToLowerAscii(std::string_view value)
{
    std::string result(value);
    for (char& c : result) {
        if (c >= 'A' && c <= 'Z') {
            c = static_cast<char>(c + ('a' - 'A'));
        }
    }
    return result;
}

// ---------------------------------------------------------------------------
// CRC-32 (IEEE polynomial, compile-time table for thread safety)
// ---------------------------------------------------------------------------

constexpr std::array<uint32_t, 256> MakeCrc32Table() noexcept
{
    std::array<uint32_t, 256> table{};
    for (uint32_t i = 0; i < 256; ++i) {
        uint32_t crc = i;
        for (int j = 0; j < 8; ++j) {
            crc = (crc >> 1) ^ ((crc & 1u) ? 0xEDB88320u : 0u);
        }
        table[i] = crc;
    }
    return table;
}

constexpr std::array<uint32_t, 256> kCrc32Table = MakeCrc32Table();

uint32_t ComputeCrc32(const uint8_t* data, size_t length) noexcept
{
    uint32_t crc = 0xFFFFFFFFu;
    for (size_t i = 0; i < length; ++i) {
        crc = kCrc32Table[(crc ^ data[i]) & 0xFFu] ^ (crc >> 8);
    }
    return crc ^ 0xFFFFFFFFu;
}

// ---------------------------------------------------------------------------
// Minimal inflate (RFC 1951 DEFLATE decompression)
// ---------------------------------------------------------------------------

class BitReader {
public:
    explicit BitReader(const uint8_t* data, size_t length)
        : _data(data), _length(length)
    {
    }

    uint32_t ReadBits(int count)
    {
        uint32_t value = 0;
        for (int i = 0; i < count; ++i) {
            if (_bytePos >= _length) {
                throw std::runtime_error("DEFLATE: unexpected end of input");
            }
            value |= (static_cast<uint32_t>((_data[_bytePos] >> _bitPos) & 1)) << i;
            ++_bitPos;
            if (_bitPos == 8) {
                _bitPos = 0;
                ++_bytePos;
            }
        }
        return value;
    }

    uint8_t ReadByte()
    {
        AlignToByte();
        if (_bytePos >= _length) {
            throw std::runtime_error("DEFLATE: unexpected end of input");
        }
        return _data[_bytePos++];
    }

    void AlignToByte()
    {
        if (_bitPos > 0) {
            _bitPos = 0;
            ++_bytePos;
        }
    }

private:
    const uint8_t* _data;
    size_t _length;
    size_t _bytePos = 0;
    int _bitPos = 0;
};

// Canonical Huffman decoder with lookup table for fast decoding.
struct HuffmanTable {
    static constexpr int MaxTableBits = 9;
    static constexpr int TableSize = 1 << MaxTableBits;

    uint32_t table[TableSize];
    bool valid;

    const uint8_t* lengthsPtr;
    int numSymbols;

    HuffmanTable() : valid(false), lengthsPtr(nullptr), numSymbols(0)
    {
        std::memset(table, 0, sizeof(table));
    }

    static HuffmanTable Build(const uint8_t* lengths, int count)
    {
        if (lengths == nullptr || count < 0) {
            throw std::runtime_error("DEFLATE: invalid Huffman symbol count");
        }

        HuffmanTable ht;
        ht.lengthsPtr = lengths;
        ht.numSymbols = count;

        int blCount[16];
        std::memset(blCount, 0, sizeof(blCount));
        for (int i = 0; i < count; ++i) {
            if (lengths[i] > 15) {
                throw std::runtime_error("DEFLATE: invalid Huffman code length");
            }
            if (lengths[i] > 0) {
                ++blCount[lengths[i]];
            }
        }

        int maxLen = 0;
        for (int i = 15; i >= 1; --i) {
            if (blCount[i] > 0) {
                maxLen = i;
                break;
            }
        }
        if (maxLen == 0) {
            ht.valid = true;
            return ht;
        }

        // Validate Kraft sum (reject over-subscribed Huffman trees) and compute
        // canonical starting codes for each bit length.
        uint32_t nextCode[16];
        std::memset(nextCode, 0, sizeof(nextCode));
        uint32_t code = 0;
        int left = 1;
        for (int bits = 1; bits <= 15; ++bits) {
            code = (code + static_cast<uint32_t>(blCount[bits - 1])) << 1;
            if (code > (1u << bits)) {
                throw std::runtime_error("DEFLATE: over-subscribed Huffman tree");
            }
            left <<= 1;
            left -= blCount[bits];
            if (left < 0) {
                throw std::runtime_error("DEFLATE: over-subscribed Huffman tree");
            }
            nextCode[bits] = code;
        }

        for (int sym = 0; sym < count; ++sym) {
            int len = lengths[sym];
            if (len == 0) {
                continue;
            }
            uint32_t symCode = nextCode[len]++;
            if (symCode >= (1u << len)) {
                throw std::runtime_error("DEFLATE: Huffman code overflow");
            }

            if (len <= MaxTableBits) {
                uint32_t entry = (static_cast<uint32_t>(sym) << 16)
                               | static_cast<uint32_t>(len);
                int shift = MaxTableBits - len;
                uint32_t base = symCode << shift;
                uint32_t fillCount = 1u << shift;
                if (base > static_cast<uint32_t>(TableSize) ||
                    fillCount > static_cast<uint32_t>(TableSize) - base) {
                    throw std::runtime_error("DEFLATE: Huffman lookup table out of bounds");
                }
                for (uint32_t j = 0; j < fillCount; ++j) {
                    ht.table[base + j] = entry;
                }
            }
        }

        ht.valid = true;
        return ht;
    }
};

int DecodeSymbol(BitReader& br, const HuffmanTable& ht)
{
    if (!ht.valid || ht.lengthsPtr == nullptr || ht.numSymbols <= 0) {
        throw std::runtime_error("DEFLATE: invalid or empty Huffman table");
    }

    uint32_t bits = 0;
    for (int i = 0; i < HuffmanTable::MaxTableBits; ++i) {
        bits = (bits << 1) | br.ReadBits(1);
        uint32_t lookupIndex = bits << (HuffmanTable::MaxTableBits - 1 - i);
        uint32_t entry = ht.table[lookupIndex];
        int len = static_cast<int>(entry & 0xFFFFu);
        if (len == i + 1) {
            return static_cast<int>(entry >> 16);
        }
    }

    int blCount[16];
    std::memset(blCount, 0, sizeof(blCount));
    for (int i = 0; i < ht.numSymbols; ++i) {
        if (ht.lengthsPtr[i] > 0 && ht.lengthsPtr[i] <= 15) {
            ++blCount[ht.lengthsPtr[i]];
        }
    }

    uint32_t nextCode[16];
    std::memset(nextCode, 0, sizeof(nextCode));
    uint32_t c = 0;
    for (int b = 1; b <= 15; ++b) {
        c = (c + static_cast<uint32_t>(blCount[b - 1])) << 1;
        nextCode[b] = c;
    }

    uint32_t code = bits;
    int codeLen = HuffmanTable::MaxTableBits;

    while (codeLen < 15) {
        code = (code << 1) | br.ReadBits(1);
        ++codeLen;

        for (int sym = 0; sym < ht.numSymbols; ++sym) {
            if (ht.lengthsPtr[sym] == codeLen) {
                uint32_t symCode = nextCode[codeLen]++;
                if (symCode == code) {
                    return sym;
                }
            }
        }
    }

    throw std::runtime_error("DEFLATE: invalid Huffman code");
}

std::vector<uint8_t> Inflate(const uint8_t* data, size_t length, size_t maxOutputSize)
{
    BitReader br(data, length);
    std::vector<uint8_t> output;

    uint8_t fixedLitLen[288];
    for (int i = 0; i <= 143; ++i) fixedLitLen[i] = 8;
    for (int i = 144; i <= 255; ++i) fixedLitLen[i] = 9;
    for (int i = 256; i <= 279; ++i) fixedLitLen[i] = 7;
    for (int i = 280; i <= 287; ++i) fixedLitLen[i] = 8;

    uint8_t fixedDist[32];
    for (int i = 0; i < 32; ++i) fixedDist[i] = 5;

    static const int lengthExtraBits[] = {
        0,0,0,0,0,0,0,0,1,1,1,1,2,2,2,2,3,3,3,3,4,4,4,4,5,5,5,5,0
    };
    static const int lengthBase[] = {
        3,4,5,6,7,8,9,10,11,13,15,17,19,23,27,31,35,43,51,59,67,83,99,115,131,163,195,227,258
    };
    static const int distExtraBits[] = {
        0,0,0,0,1,1,2,2,3,3,4,4,5,5,6,6,7,7,8,8,9,9,10,10,11,11,12,12,13,13
    };
    static const int distBase[] = {
        1,2,3,4,5,7,9,13,17,25,33,49,65,97,129,193,257,385,513,769,1025,1537,2049,3073,4097,6145,8193,12289,16385,24577
    };

    bool bfinal = false;
    while (!bfinal) {
        bfinal = br.ReadBits(1) != 0;
        int btype = static_cast<int>(br.ReadBits(2));

        if (btype == 0) {
            br.AlignToByte();
            uint16_t len = static_cast<uint16_t>(br.ReadBits(8) | (br.ReadBits(8) << 8));
            uint16_t nlen = static_cast<uint16_t>(br.ReadBits(8) | (br.ReadBits(8) << 8));
            if (static_cast<uint16_t>(len ^ nlen) != 0xFFFFu) {
                throw std::runtime_error("DEFLATE: invalid stored block length checksum");
            }
            if (static_cast<size_t>(len) > maxOutputSize - output.size()) {
                throw std::runtime_error("ZIP: decompressed entry exceeds maximum allowed size");
            }
            for (uint16_t i = 0; i < len; ++i) {
                output.push_back(br.ReadByte());
            }
        } else if (btype == 1 || btype == 2) {
            HuffmanTable litLenTable;
            HuffmanTable distTable;
            uint8_t dynLitLen[288];
            uint8_t dynDist[32];

            if (btype == 1) {
                litLenTable = HuffmanTable::Build(fixedLitLen, 288);
                distTable = HuffmanTable::Build(fixedDist, 32);
            } else {
                int hlit = static_cast<int>(br.ReadBits(5)) + 257;
                int hdist = static_cast<int>(br.ReadBits(5)) + 1;
                int hclen = static_cast<int>(br.ReadBits(4)) + 4;

                if (hlit > 288 || hdist > 32) {
                    throw std::runtime_error("DEFLATE: dynamic Huffman header counts out of range");
                }

                static const int codeLenOrder[] = {
                    16,17,18,0,8,7,9,6,10,5,11,4,12,3,13,2,14,1,15
                };

                uint8_t codeLengths[19];
                std::memset(codeLengths, 0, sizeof(codeLengths));
                for (int i = 0; i < hclen; ++i) {
                    codeLengths[codeLenOrder[i]] = static_cast<uint8_t>(br.ReadBits(3));
                }

                HuffmanTable codeLenTable = HuffmanTable::Build(codeLengths, 19);

                int totalCodes = hlit + hdist;
                uint8_t allLengths[288 + 32];
                std::memset(allLengths, 0, sizeof(allLengths));

                int pos = 0;
                while (pos < totalCodes) {
                    int sym = DecodeSymbol(br, codeLenTable);
                    if (sym <= 15) {
                        allLengths[pos++] = static_cast<uint8_t>(sym);
                    } else if (sym == 16) {
                        if (pos == 0) {
                            throw std::runtime_error("DEFLATE: invalid repeat code");
                        }
                        int repeat = static_cast<int>(br.ReadBits(2)) + 3;
                        if (pos + repeat > totalCodes) {
                            throw std::runtime_error("DEFLATE: repeat code overflows code-length table");
                        }
                        uint8_t prev = allLengths[pos - 1];
                        for (int j = 0; j < repeat; ++j) {
                            allLengths[pos++] = prev;
                        }
                    } else if (sym == 17) {
                        int repeat = static_cast<int>(br.ReadBits(3)) + 3;
                        if (pos + repeat > totalCodes) {
                            throw std::runtime_error("DEFLATE: zero-repeat code overflows code-length table");
                        }
                        for (int j = 0; j < repeat; ++j) {
                            allLengths[pos++] = 0;
                        }
                    } else if (sym == 18) {
                        int repeat = static_cast<int>(br.ReadBits(7)) + 11;
                        if (pos + repeat > totalCodes) {
                            throw std::runtime_error("DEFLATE: zero-repeat code overflows code-length table");
                        }
                        for (int j = 0; j < repeat; ++j) {
                            allLengths[pos++] = 0;
                        }
                    } else {
                        throw std::runtime_error("DEFLATE: invalid code length symbol");
                    }
                }

                std::memcpy(dynLitLen, allLengths, static_cast<size_t>(hlit));
                std::memcpy(dynDist, allLengths + hlit, static_cast<size_t>(hdist));
                litLenTable = HuffmanTable::Build(dynLitLen, hlit);
                distTable = HuffmanTable::Build(dynDist, hdist);
            }

            for (;;) {
                int sym = DecodeSymbol(br, litLenTable);

                if (sym < 256) {
                    if (output.size() >= maxOutputSize) {
                        throw std::runtime_error("ZIP: decompressed entry exceeds maximum allowed size");
                    }
                    output.push_back(static_cast<uint8_t>(sym));
                } else if (sym == 256) {
                    break;
                } else {
                    int lenIdx = sym - 257;
                    if (lenIdx < 0 || lenIdx > 28) {
                        throw std::runtime_error("DEFLATE: invalid length code");
                    }
                    int lenVal = lengthBase[lenIdx];
                    if (lengthExtraBits[lenIdx] > 0) {
                        lenVal += static_cast<int>(br.ReadBits(lengthExtraBits[lenIdx]));
                    }

                    int distSym = DecodeSymbol(br, distTable);
                    if (distSym < 0 || distSym > 29) {
                        throw std::runtime_error("DEFLATE: invalid distance code");
                    }
                    int distance = distBase[distSym];
                    if (distExtraBits[distSym] > 0) {
                        distance += static_cast<int>(br.ReadBits(distExtraBits[distSym]));
                    }

                    if (distance <= 0 || static_cast<size_t>(distance) > output.size()) {
                        throw std::runtime_error("DEFLATE: back-reference distance exceeds output history");
                    }
                    if (static_cast<size_t>(lenVal) > maxOutputSize - output.size()) {
                        throw std::runtime_error("ZIP: decompressed entry exceeds maximum allowed size");
                    }

                    size_t start = output.size() - static_cast<size_t>(distance);
                    for (int j = 0; j < lenVal; ++j) {
                        output.push_back(output[start + static_cast<size_t>(j)]);
                    }
                }
            }
        } else {
            throw std::runtime_error("DEFLATE: reserved block type encountered");
        }
    }

    return output;
}

// ---------------------------------------------------------------------------
// ZIP format byte-level helpers
// ---------------------------------------------------------------------------

uint16_t ReadU16(const uint8_t* p) noexcept
{
    return static_cast<uint16_t>(p[0]) | (static_cast<uint16_t>(p[1]) << 8);
}

uint32_t ReadU32(const uint8_t* p) noexcept
{
    return static_cast<uint32_t>(p[0])
         | (static_cast<uint32_t>(p[1]) << 8)
         | (static_cast<uint32_t>(p[2]) << 16)
         | (static_cast<uint32_t>(p[3]) << 24);
}

void WriteU16(std::vector<uint8_t>& out, uint16_t value)
{
    out.push_back(static_cast<uint8_t>(value & 0xFF));
    out.push_back(static_cast<uint8_t>((value >> 8) & 0xFF));
}

void WriteU32(std::vector<uint8_t>& out, uint32_t value)
{
    out.push_back(static_cast<uint8_t>(value & 0xFF));
    out.push_back(static_cast<uint8_t>((value >> 8) & 0xFF));
    out.push_back(static_cast<uint8_t>((value >> 16) & 0xFF));
    out.push_back(static_cast<uint8_t>((value >> 24) & 0xFF));
}

void WriteBytes(std::vector<uint8_t>& out, const uint8_t* data, size_t length)
{
    out.insert(out.end(), data, data + length);
}

void WriteBytes(std::vector<uint8_t>& out, const std::vector<uint8_t>& data)
{
    out.insert(out.end(), data.begin(), data.end());
}

}  // anonymous namespace

// ---------------------------------------------------------------------------
// ZipArchiveEntry
// ---------------------------------------------------------------------------

ZipArchiveEntry::ZipArchiveEntry()
    : _isNull(true)
{
}

ZipArchiveEntry::ZipArchiveEntry(std::string fullName, std::vector<uint8_t> data)
    : _fullName(std::move(fullName))
    , _data(std::move(data))
    , _isNull(false)
{
}

bool ZipArchiveEntry::IsNull() const noexcept
{
    return _isNull;
}

const std::vector<uint8_t>& ZipArchiveEntry::Open() const
{
    return _data;
}

const std::string& ZipArchiveEntry::GetFullName() const noexcept
{
    return _fullName;
}

// ---------------------------------------------------------------------------
// ZipArchive
// ---------------------------------------------------------------------------

ZipArchive::ZipArchive() = default;

ZipArchiveEntry ZipArchive::GetEntry(std::string_view uri) const
{
    const std::string key = ToLowerAscii(NormalizeUri(uri));
    const auto it = _entries.find(key);
    if (it == _entries.end()) {
        return ZipArchiveEntry();
    }
    return ZipArchiveEntry(it->second.storedName, it->second.data);
}

bool ZipArchive::HasEntry(std::string_view uri) const
{
    const std::string key = ToLowerAscii(NormalizeUri(uri));
    return _entries.find(key) != _entries.end();
}

std::vector<std::string> ZipArchive::GetEntryNames() const
{
    std::vector<std::string> names;
    names.reserve(_entries.size());
    for (const auto& pair : _entries) {
        names.push_back(pair.second.storedName);
    }
    std::sort(names.begin(), names.end());
    return names;
}

void ZipArchive::AddEntry(std::string_view uri, std::vector<uint8_t> data)
{
    std::string normalized = NormalizeUri(uri);
    const std::string key = ToLowerAscii(normalized);
    _entries[key] = EntryRecord{std::move(normalized), std::move(data)};
}

size_t ZipArchive::GetEntryCount() const noexcept
{
    return _entries.size();
}

// ---------------------------------------------------------------------------
// ZipArchive::FromZipBytes
// ---------------------------------------------------------------------------

ZipArchive ZipArchive::FromZipBytes(const std::vector<uint8_t>& zipData)
{
    ZipArchive archive;

    if (zipData.size() < 22) {
        throw std::runtime_error("ZIP: data too small to be a valid archive");
    }

    // Locate the end of central directory record (EOCD, signature 0x06054b50).
    size_t eocdOffset = 0;
    bool found = false;
    size_t searchStart = (zipData.size() >= 65536 + 22)
                       ? zipData.size() - 65557
                       : 0;
    for (size_t i = zipData.size() - 22; i >= searchStart; --i) {
        if (ReadU32(zipData.data() + i) == 0x06054b50u) {
            eocdOffset = i;
            found = true;
            break;
        }
        if (i == 0) break;
    }

    if (!found) {
        throw std::runtime_error("ZIP: end of central directory not found");
    }

    const uint8_t* eocd = zipData.data() + eocdOffset;
    uint16_t totalEntries = ReadU16(eocd + 10);
    uint32_t cdSize = ReadU32(eocd + 12);
    uint32_t cdOffset = ReadU32(eocd + 16);

    if (cdSize == 0xFFFFFFFFu || cdOffset == 0xFFFFFFFFu) {
        throw std::runtime_error("ZIP: ZIP64 archives are not supported");
    }
    if (totalEntries == 0xFFFFu && eocdOffset >= 20 &&
        ReadU32(zipData.data() + eocdOffset - 20) == 0x07064b50u) {
        throw std::runtime_error("ZIP: ZIP64 archives are not supported");
    }

    if (static_cast<uint64_t>(cdOffset) + static_cast<uint64_t>(cdSize) > zipData.size()) {
        throw std::runtime_error("ZIP: central directory extends beyond file");
    }

    const uint8_t* cd = zipData.data() + cdOffset;
    size_t cdPos = 0;
    uint64_t totalUncompressed = 0;

    for (uint16_t entry = 0; entry < totalEntries; ++entry) {
        if (cdPos + 46 > cdSize) {
            throw std::runtime_error("ZIP: central directory truncated");
        }

        const uint8_t* cde = cd + cdPos;
        if (ReadU32(cde) != 0x02014b50u) {
            throw std::runtime_error("ZIP: invalid central directory entry signature");
        }

        uint16_t flags = ReadU16(cde + 8);
        uint16_t compressionMethod = ReadU16(cde + 10);
        uint32_t crc32 = ReadU32(cde + 16);
        uint32_t compressedSize = ReadU32(cde + 20);
        uint32_t uncompressedSize = ReadU32(cde + 24);
        uint16_t filenameLength = ReadU16(cde + 28);
        uint16_t extraFieldLength = ReadU16(cde + 30);
        uint16_t fileCommentLength = ReadU16(cde + 32);
        uint32_t localHeaderOffset = ReadU32(cde + 42);

        if ((flags & 0x0001u) != 0) {
            throw std::runtime_error("ZIP: encrypted entries are not supported");
        }
        if (compressedSize == 0xFFFFFFFFu || uncompressedSize == 0xFFFFFFFFu ||
            localHeaderOffset == 0xFFFFFFFFu) {
            throw std::runtime_error("ZIP: ZIP64 entries are not supported");
        }

        const size_t entryMetaLen = static_cast<size_t>(filenameLength) +
                                    static_cast<size_t>(extraFieldLength) +
                                    static_cast<size_t>(fileCommentLength);
        if (cdPos + 46 + entryMetaLen > cdSize) {
            throw std::runtime_error("ZIP: central directory entry extends beyond bounds");
        }

        std::string filename(reinterpret_cast<const char*>(cde + 46), filenameLength);
        cdPos += 46 + entryMetaLen;

        if (static_cast<uint64_t>(localHeaderOffset) + 30u > zipData.size()) {
            throw std::runtime_error("ZIP: local file header extends beyond file");
        }

        const uint8_t* lfh = zipData.data() + localHeaderOffset;
        if (ReadU32(lfh) != 0x04034b50u) {
            throw std::runtime_error("ZIP: invalid local file header signature");
        }

        uint16_t lfhFlags = ReadU16(lfh + 6);
        if ((lfhFlags & 0x0001u) != 0) {
            throw std::runtime_error("ZIP: encrypted entries are not supported");
        }

        uint16_t lfhFilenameLen = ReadU16(lfh + 26);
        uint16_t lfhExtraLen = ReadU16(lfh + 28);
        uint64_t dataOffset = static_cast<uint64_t>(localHeaderOffset) + 30u +
                              static_cast<uint64_t>(lfhFilenameLen) +
                              static_cast<uint64_t>(lfhExtraLen);

        if (dataOffset + static_cast<uint64_t>(compressedSize) > zipData.size()) {
            throw std::runtime_error("ZIP: file data extends beyond archive");
        }

        if (uncompressedSize > kMaxEntryUncompressedSize) {
            throw std::runtime_error("ZIP: entry exceeds maximum uncompressed size");
        }
        if (totalUncompressed + uncompressedSize > kMaxTotalUncompressedSize) {
            throw std::runtime_error("ZIP: archive exceeds maximum total uncompressed size");
        }

        const uint8_t* fileData = zipData.data() + static_cast<size_t>(dataOffset);
        std::vector<uint8_t> entryData;

        if (compressionMethod == 0) {
            if (compressedSize != uncompressedSize) {
                throw std::runtime_error("ZIP: stored entry compressed and uncompressed sizes differ");
            }
            entryData.assign(fileData, fileData + compressedSize);
        } else if (compressionMethod == 8) {
            const uint64_t budgetLimit = (std::min)(
                static_cast<uint64_t>(kMaxEntryUncompressedSize),
                kMaxTotalUncompressedSize - totalUncompressed);
            const size_t entryLimit = static_cast<size_t>(
                (std::min)(static_cast<uint64_t>(uncompressedSize), budgetLimit));
            entryData = Inflate(fileData, compressedSize, entryLimit);
            if (entryData.size() != static_cast<size_t>(uncompressedSize)) {
                throw std::runtime_error("ZIP: decompressed entry size does not match header");
            }
        } else {
            throw std::runtime_error("ZIP: unsupported compression method");
        }

        uint32_t computedCrc = ComputeCrc32(entryData.data(), entryData.size());
        if (computedCrc != crc32) {
            throw std::runtime_error("ZIP: CRC-32 mismatch");
        }

        totalUncompressed += entryData.size();
        if (totalUncompressed > kMaxTotalUncompressedSize) {
            throw std::runtime_error("ZIP: archive exceeds maximum total uncompressed size");
        }

        archive.AddEntry(filename, std::move(entryData));
    }

    return archive;
}

// ---------------------------------------------------------------------------
// ZipArchive::ToZipBytes
// ---------------------------------------------------------------------------

std::vector<uint8_t> ZipArchive::ToZipBytes() const
{
    std::vector<uint8_t> out;

    struct CdEntry {
        std::vector<uint8_t> header;
    };
    std::vector<CdEntry> centralDir;

    // Sort entries by stored name for deterministic output.
    std::vector<const EntryRecord*> sorted;
    sorted.reserve(_entries.size());
    for (const auto& pair : _entries) {
        sorted.push_back(&pair.second);
    }
    std::sort(sorted.begin(), sorted.end(),
        [](const EntryRecord* a, const EntryRecord* b) {
            return a->storedName < b->storedName;
        });

    for (const EntryRecord* record : sorted) {
        const std::string& name = record->storedName;
        const std::vector<uint8_t>& data = record->data;

        uint32_t crc = ComputeCrc32(data.data(), data.size());
        uint32_t size = static_cast<uint32_t>(data.size());
        uint32_t offset = static_cast<uint32_t>(out.size());

        // Local file header (STORED compression, method 0, UTF-8 filename flag 0x0800)
        WriteU32(out, 0x04034b50u);
        WriteU16(out, 20);
        WriteU16(out, kUtf8FilenameFlag);
        WriteU16(out, 0);
        WriteU16(out, 0);
        WriteU16(out, 0);
        WriteU32(out, crc);
        WriteU32(out, size);
        WriteU32(out, size);
        WriteU16(out, static_cast<uint16_t>(name.size()));
        WriteU16(out, 0);
        WriteBytes(out, reinterpret_cast<const uint8_t*>(name.data()), name.size());
        WriteBytes(out, data);

        // Central directory entry (UTF-8 filename flag 0x0800)
        CdEntry cde;
        WriteU32(cde.header, 0x02014b50u);
        WriteU16(cde.header, 20);
        WriteU16(cde.header, 20);
        WriteU16(cde.header, kUtf8FilenameFlag);
        WriteU16(cde.header, 0);
        WriteU16(cde.header, 0);
        WriteU16(cde.header, 0);
        WriteU32(cde.header, crc);
        WriteU32(cde.header, size);
        WriteU32(cde.header, size);
        WriteU16(cde.header, static_cast<uint16_t>(name.size()));
        WriteU16(cde.header, 0);
        WriteU16(cde.header, 0);
        WriteU16(cde.header, 0);
        WriteU16(cde.header, 0);
        WriteU32(cde.header, 0);
        WriteU32(cde.header, offset);
        WriteBytes(cde.header, reinterpret_cast<const uint8_t*>(name.data()), name.size());
        centralDir.push_back(std::move(cde));
    }

    uint32_t cdStart = static_cast<uint32_t>(out.size());
    for (const auto& cde : centralDir) {
        WriteBytes(out, cde.header);
    }
    uint32_t cdSize = static_cast<uint32_t>(out.size()) - cdStart;

    // End of central directory record
    WriteU32(out, 0x06054b50u);
    WriteU16(out, 0);
    WriteU16(out, 0);
    WriteU16(out, static_cast<uint16_t>(sorted.size()));
    WriteU16(out, static_cast<uint16_t>(sorted.size()));
    WriteU32(out, cdSize);
    WriteU32(out, cdStart);
    WriteU16(out, 0);

    return out;
}

}}  // namespace Aspose::Cells_FOSS
