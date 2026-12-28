#pragma once

#include <cstdint>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

/// Represents an entry in a ZipArchive. Default-constructed instances are null.
class ZipArchiveEntry {
public:
    ZipArchiveEntry();

    bool IsNull() const noexcept;

    /// Reads the entry content.
    const std::vector<uint8_t>& Open() const;

    /// Gets the full name/path of the entry.
    const std::string& GetFullName() const noexcept;

private:
    std::string _fullName;
    std::vector<uint8_t> _data;
    bool _isNull;

    friend class ZipArchive;
    ZipArchiveEntry(std::string fullName, std::vector<uint8_t> data);
};

/// In-memory representation of a ZIP archive.
class ZipArchive {
public:
    ZipArchive();

    /// Parses a ZIP archive from raw bytes. Throws std::runtime_error on
    /// invalid or corrupt data.
    static ZipArchive FromZipBytes(const std::vector<uint8_t>& zipData);

    /// Serializes this archive to ZIP bytes using STORED (no compression).
    std::vector<uint8_t> ToZipBytes() const;

    /// Gets an entry by URI (case-insensitive OPC lookup).
    /// Returns a null ZipArchiveEntry if not found.
    ZipArchiveEntry GetEntry(std::string_view uri) const;

    /// Returns true if an entry matching the normalized URI exists (case-insensitive).
    bool HasEntry(std::string_view uri) const;

    /// Returns all stored entry names sorted lexicographically.
    std::vector<std::string> GetEntryNames() const;

    /// Adds or replaces an entry (case-insensitive match replaces existing entry
    /// and updates the stored entry name).
    void AddEntry(std::string_view uri, std::vector<uint8_t> data);

    /// Gets the number of entries.
    size_t GetEntryCount() const noexcept;

private:
    struct EntryRecord {
        std::string storedName;
        std::vector<uint8_t> data;
    };

    // Keyed by ASCII-lowercased normalized URI for case-insensitive OPC lookup.
    std::unordered_map<std::string, EntryRecord> _entries;
};

}}  // namespace Aspose::Cells_FOSS
