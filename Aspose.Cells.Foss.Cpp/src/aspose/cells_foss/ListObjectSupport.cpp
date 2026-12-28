#include "ListObjectSupport.h"

#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/core/CellAddress.h"
#include "aspose/cells_foss/core/CellRecord.h"
#include "aspose/cells_foss/core/DefinedNameModel.h"
#include "aspose/cells_foss/core/ListColumnModel.h"
#include "aspose/cells_foss/core/ListObjectModel.h"
#include "aspose/cells_foss/core/WorkbookModel.h"
#include "aspose/cells_foss/core/WorksheetModel.h"

#include <cctype>
#include <cstdint>
#include <string>
#include <unordered_set>

namespace Aspose {
namespace Cells_FOSS {

namespace {

std::string ToLowerAscii(std::string_view value)
{
    std::string result;
    result.reserve(value.size());
    for (char ch : value) {
        result.push_back(static_cast<char>(std::tolower(static_cast<unsigned char>(ch))));
    }
    return result;
}

bool DecodeUtf8CodePoint(std::string_view text, std::size_t& index, std::uint32_t& codePoint) noexcept
{
    if (index >= text.size()) {
        return false;
    }

    const auto b0 = static_cast<unsigned char>(text[index]);
    if (b0 < 0x80) {
        codePoint = b0;
        ++index;
        return true;
    }

    if ((b0 & 0xE0) == 0xC0 && index + 1 < text.size()) {
        const auto b1 = static_cast<unsigned char>(text[index + 1]);
        if ((b1 & 0xC0) != 0x80) {
            return false;
        }
        codePoint = ((static_cast<std::uint32_t>(b0 & 0x1F)) << 6) |
                    static_cast<std::uint32_t>(b1 & 0x3F);
        if (codePoint < 0x80) {
            return false;
        }
        index += 2;
        return true;
    }

    if ((b0 & 0xF0) == 0xE0 && index + 2 < text.size()) {
        const auto b1 = static_cast<unsigned char>(text[index + 1]);
        const auto b2 = static_cast<unsigned char>(text[index + 2]);
        if ((b1 & 0xC0) != 0x80 || (b2 & 0xC0) != 0x80) {
            return false;
        }
        codePoint = ((static_cast<std::uint32_t>(b0 & 0x0F)) << 12) |
                    ((static_cast<std::uint32_t>(b1 & 0x3F)) << 6) |
                    static_cast<std::uint32_t>(b2 & 0x3F);
        if (codePoint < 0x800 || (codePoint >= 0xD800 && codePoint <= 0xDFFF)) {
            return false;
        }
        index += 3;
        return true;
    }

    if ((b0 & 0xF8) == 0xF0 && index + 3 < text.size()) {
        const auto b1 = static_cast<unsigned char>(text[index + 1]);
        const auto b2 = static_cast<unsigned char>(text[index + 2]);
        const auto b3 = static_cast<unsigned char>(text[index + 3]);
        if ((b1 & 0xC0) != 0x80 || (b2 & 0xC0) != 0x80 || (b3 & 0xC0) != 0x80) {
            return false;
        }
        codePoint = ((static_cast<std::uint32_t>(b0 & 0x07)) << 18) |
                    ((static_cast<std::uint32_t>(b1 & 0x3F)) << 12) |
                    ((static_cast<std::uint32_t>(b2 & 0x3F)) << 6) |
                    static_cast<std::uint32_t>(b3 & 0x3F);
        if (codePoint < 0x10000 || codePoint > 0x10FFFF) {
            return false;
        }
        index += 4;
        return true;
    }

    return false;
}

bool IsWhitespaceCodePoint(std::uint32_t cp) noexcept
{
    if (cp <= 0x20) {
        return cp == ' ' || cp == '\t' || cp == '\r' || cp == '\n' || cp == '\v' || cp == '\f';
    }
    return cp == 0x0085 || cp == 0x00A0 || cp == 0x1680 ||
           (cp >= 0x2000 && cp <= 0x200A) ||
           cp == 0x2028 || cp == 0x2029 || cp == 0x202F ||
           cp == 0x205F || cp == 0x3000 || cp == 0xFEFF;
}

bool IsValidStartCodePoint(std::uint32_t cp) noexcept
{
    if (cp < 0x80) {
        return (cp >= 'A' && cp <= 'Z') ||
               (cp >= 'a' && cp <= 'z') ||
               cp == '_' || cp == '\\';
    }

    if (IsWhitespaceCodePoint(cp) || (cp >= 0x0080 && cp <= 0x009F)) {
        return false;
    }

    // Reject common non-letter Latin-1 symbols/punctuation and multiplication/division signs.
    if (cp < 0x00C0 || cp == 0x00D7 || cp == 0x00F7) {
        return false;
    }

    // Reject general punctuation, arrows, math/box symbols, CJK symbols & punctuation.
    if ((cp >= 0x2000 && cp <= 0x2BFF) || (cp >= 0x3000 && cp <= 0x303F)) {
        return false;
    }

    return true;
}

std::string ResolveBaseColumnName(
    const Core::WorksheetModel& worksheetModel,
    int headerRow,
    int columnIndex,
    bool hasHeaders,
    int defaultColumnNumber)
{
    if (hasHeaders) {
        const Core::CellAddress address(headerRow, columnIndex);
        const auto it = worksheetModel.GetCells().find(address);
        if (it != worksheetModel.GetCells().end() && it->second.GetValue().IsString()) {
            const std::string& name = it->second.GetValue().AsString();
            if (!name.empty()) {
                return name;
            }
        }
    }

    return "Column" + std::to_string(defaultColumnNumber);
}

struct StyleNameEntry {
    TableStyleType type;
    const char* name;
};

constexpr StyleNameEntry kBuiltInTableStyles[] = {
    {TableStyleType::TableStyleLight1, "TableStyleLight1"},
    {TableStyleType::TableStyleLight2, "TableStyleLight2"},
    {TableStyleType::TableStyleLight3, "TableStyleLight3"},
    {TableStyleType::TableStyleLight4, "TableStyleLight4"},
    {TableStyleType::TableStyleLight5, "TableStyleLight5"},
    {TableStyleType::TableStyleLight6, "TableStyleLight6"},
    {TableStyleType::TableStyleLight7, "TableStyleLight7"},
    {TableStyleType::TableStyleLight8, "TableStyleLight8"},
    {TableStyleType::TableStyleLight9, "TableStyleLight9"},
    {TableStyleType::TableStyleLight10, "TableStyleLight10"},
    {TableStyleType::TableStyleLight11, "TableStyleLight11"},
    {TableStyleType::TableStyleLight12, "TableStyleLight12"},
    {TableStyleType::TableStyleLight13, "TableStyleLight13"},
    {TableStyleType::TableStyleLight14, "TableStyleLight14"},
    {TableStyleType::TableStyleLight15, "TableStyleLight15"},
    {TableStyleType::TableStyleLight16, "TableStyleLight16"},
    {TableStyleType::TableStyleLight17, "TableStyleLight17"},
    {TableStyleType::TableStyleLight18, "TableStyleLight18"},
    {TableStyleType::TableStyleLight19, "TableStyleLight19"},
    {TableStyleType::TableStyleLight20, "TableStyleLight20"},
    {TableStyleType::TableStyleLight21, "TableStyleLight21"},
    {TableStyleType::TableStyleMedium1, "TableStyleMedium1"},
    {TableStyleType::TableStyleMedium2, "TableStyleMedium2"},
    {TableStyleType::TableStyleMedium3, "TableStyleMedium3"},
    {TableStyleType::TableStyleMedium4, "TableStyleMedium4"},
    {TableStyleType::TableStyleMedium5, "TableStyleMedium5"},
    {TableStyleType::TableStyleMedium6, "TableStyleMedium6"},
    {TableStyleType::TableStyleMedium7, "TableStyleMedium7"},
    {TableStyleType::TableStyleMedium8, "TableStyleMedium8"},
    {TableStyleType::TableStyleMedium9, "TableStyleMedium9"},
    {TableStyleType::TableStyleMedium10, "TableStyleMedium10"},
    {TableStyleType::TableStyleMedium11, "TableStyleMedium11"},
    {TableStyleType::TableStyleMedium12, "TableStyleMedium12"},
    {TableStyleType::TableStyleMedium13, "TableStyleMedium13"},
    {TableStyleType::TableStyleMedium14, "TableStyleMedium14"},
    {TableStyleType::TableStyleMedium15, "TableStyleMedium15"},
    {TableStyleType::TableStyleMedium16, "TableStyleMedium16"},
    {TableStyleType::TableStyleMedium17, "TableStyleMedium17"},
    {TableStyleType::TableStyleMedium18, "TableStyleMedium18"},
    {TableStyleType::TableStyleMedium19, "TableStyleMedium19"},
    {TableStyleType::TableStyleMedium20, "TableStyleMedium20"},
    {TableStyleType::TableStyleMedium21, "TableStyleMedium21"},
    {TableStyleType::TableStyleMedium22, "TableStyleMedium22"},
    {TableStyleType::TableStyleMedium23, "TableStyleMedium23"},
    {TableStyleType::TableStyleMedium24, "TableStyleMedium24"},
    {TableStyleType::TableStyleMedium25, "TableStyleMedium25"},
    {TableStyleType::TableStyleMedium26, "TableStyleMedium26"},
    {TableStyleType::TableStyleMedium27, "TableStyleMedium27"},
    {TableStyleType::TableStyleMedium28, "TableStyleMedium28"},
    {TableStyleType::TableStyleDark1, "TableStyleDark1"},
    {TableStyleType::TableStyleDark2, "TableStyleDark2"},
    {TableStyleType::TableStyleDark3, "TableStyleDark3"},
    {TableStyleType::TableStyleDark4, "TableStyleDark4"},
    {TableStyleType::TableStyleDark5, "TableStyleDark5"},
    {TableStyleType::TableStyleDark6, "TableStyleDark6"},
    {TableStyleType::TableStyleDark7, "TableStyleDark7"},
    {TableStyleType::TableStyleDark8, "TableStyleDark8"},
    {TableStyleType::TableStyleDark9, "TableStyleDark9"},
    {TableStyleType::TableStyleDark10, "TableStyleDark10"},
    {TableStyleType::TableStyleDark11, "TableStyleDark11"},
};

}  // namespace

void ListObjectSupport::ValidateRange(
    int startRow, int startColumn, int endRow, int endColumn)
{
    if (startRow < 0 || startRow >= MaxRowCount) {
        throw CellsException("Table startRow is out of valid Excel row bounds.");
    }
    if (startColumn < 0 || startColumn >= MaxColumnCount) {
        throw CellsException("Table startColumn is out of valid Excel column bounds.");
    }
    if (endRow < startRow || endRow >= MaxRowCount) {
        throw CellsException("Table endRow must be >= startRow and within Excel row bounds.");
    }
    if (endColumn < startColumn || endColumn >= MaxColumnCount) {
        throw CellsException("Table endColumn must be >= startColumn and within Excel column bounds.");
    }
}

void ListObjectSupport::ValidateDisplayName(std::string_view displayName)
{
    if (displayName.empty()) {
        throw CellsException("Table DisplayName must be non-empty.");
    }

    std::size_t index = 0;
    std::uint32_t firstCodePoint = 0;
    if (!DecodeUtf8CodePoint(displayName, index, firstCodePoint) ||
        !IsValidStartCodePoint(firstCodePoint)) {
        throw CellsException(
            "Table DisplayName '" + std::string(displayName) +
            "' must start with a letter, '_' or '\\'.");
    }

    // Check remaining code points for whitespace.
    while (index < displayName.size()) {
        std::uint32_t cp = 0;
        if (!DecodeUtf8CodePoint(displayName, index, cp)) {
            // Advance past malformed byte to avoid infinite loop while still checking ASCII whitespace.
            const auto ch = static_cast<unsigned char>(displayName[index++]);
            if (std::isspace(ch)) {
                throw CellsException(
                    "Table DisplayName '" + std::string(displayName) +
                    "' must not contain whitespace.");
            }
            continue;
        }
        if (IsWhitespaceCodePoint(cp)) {
            throw CellsException(
                "Table DisplayName '" + std::string(displayName) +
                "' must not contain whitespace.");
        }
    }
}

bool ListObjectSupport::EqualsIgnoreCaseAscii(
    std::string_view left, std::string_view right) noexcept
{
    if (left.size() != right.size()) {
        return false;
    }
    for (std::size_t i = 0; i < left.size(); ++i) {
        if (std::tolower(static_cast<unsigned char>(left[i])) !=
            std::tolower(static_cast<unsigned char>(right[i]))) {
            return false;
        }
    }
    return true;
}

bool ListObjectSupport::IsNameUsedInWorkbook(
    const Core::WorkbookModel* workbookModel,
    const Core::WorksheetModel* fallbackWorksheet,
    std::string_view candidate,
    const Core::ListObjectModel* skipModel) noexcept
{
    if (workbookModel != nullptr) {
        for (const auto& ws : workbookModel->GetWorksheets()) {
            if (!ws) {
                continue;
            }
            for (const auto& table : ws->GetListObjects()) {
                if (!table || table.get() == skipModel) {
                    continue;
                }
                if (EqualsIgnoreCaseAscii(table->GetDisplayName(), candidate) ||
                    EqualsIgnoreCaseAscii(table->GetName(), candidate)) {
                    return true;
                }
            }
        }

        for (const auto& definedName : workbookModel->GetDefinedNames()) {
            if (EqualsIgnoreCaseAscii(definedName.GetName(), candidate)) {
                return true;
            }
        }
        return false;
    }

    if (fallbackWorksheet != nullptr) {
        for (const auto& table : fallbackWorksheet->GetListObjects()) {
            if (!table || table.get() == skipModel) {
                continue;
            }
            if (EqualsIgnoreCaseAscii(table->GetDisplayName(), candidate) ||
                EqualsIgnoreCaseAscii(table->GetName(), candidate)) {
                return true;
            }
        }
    }

    return false;
}

void ListObjectSupport::ValidateUniqueDisplayName(
    const Core::WorkbookModel* workbookModel,
    const Core::WorksheetModel* fallbackWorksheet,
    std::string_view displayName,
    const Core::ListObjectModel* skipModel)
{
    if (IsNameUsedInWorkbook(workbookModel, fallbackWorksheet, displayName, skipModel)) {
        throw CellsException(
            "A table or defined name '" + std::string(displayName) +
            "' already exists in this workbook.");
    }
}

int ListObjectSupport::FindNextAvailableTableNumber(
    const Core::WorkbookModel& workbookModel)
{
    int tableNumber = 1;
    while (true) {
        const std::string candidate = "Table" + std::to_string(tableNumber);
        if (!IsNameUsedInWorkbook(&workbookModel, nullptr, candidate, nullptr)) {
            return tableNumber;
        }
        ++tableNumber;
    }
}

void ListObjectSupport::ValidateNoOverlap(
    const std::vector<std::shared_ptr<Core::ListObjectModel>>& existing,
    int startRow,
    int startColumn,
    int endRow,
    int endColumn,
    const Core::ListObjectModel* skipModel)
{
    for (const auto& other : existing) {
        if (!other || other.get() == skipModel) {
            continue;
        }
        if (RangesOverlap(startRow, startColumn, endRow, endColumn,
                          other->GetStartRow(), other->GetStartColumn(),
                          other->GetEndRow(), other->GetEndColumn())) {
            throw CellsException(
                "The table range overlaps with existing table '" +
                other->GetDisplayName() + "'.");
        }
    }
}

bool ListObjectSupport::RangesOverlap(
    int r1s, int c1s, int r1e, int c1e,
    int r2s, int c2s, int r2e, int c2e) noexcept
{
    return r1s <= r2e && r2s <= r1e && c1s <= c2e && c2s <= c1e;
}

std::shared_ptr<Core::ListObjectModel> ListObjectSupport::CreateModel(
    const Core::WorksheetModel& worksheetModel,
    int startRow,
    int startColumn,
    int endRow,
    int endColumn,
    bool hasHeaders,
    int tableNumber)
{
    const std::string displayName = "Table" + std::to_string(tableNumber);
    auto model = std::make_shared<Core::ListObjectModel>();
    model->SetDisplayName(displayName);
    model->SetName(displayName);
    model->SetStartRow(startRow);
    model->SetStartColumn(startColumn);
    model->SetEndRow(endRow);
    model->SetEndColumn(endColumn);
    model->SetShowHeaderRow(hasHeaders);
    model->SetHasAutoFilter(hasHeaders);

    RebuildColumns(*model, worksheetModel);
    return model;
}

void ListObjectSupport::RebuildColumns(
    Core::ListObjectModel& model,
    const Core::WorksheetModel& worksheetModel)
{
    model.GetColumns().clear();
    const int columnCount = model.GetEndColumn() - model.GetStartColumn() + 1;
    model.GetColumns().reserve(static_cast<std::size_t>(columnCount));

    std::unordered_set<std::string> usedLowerNames;
    usedLowerNames.reserve(static_cast<std::size_t>(columnCount));

    for (int c = 0; c < columnCount; ++c) {
        const std::string baseName = ResolveBaseColumnName(
            worksheetModel, model.GetStartRow(), model.GetStartColumn() + c,
            model.GetShowHeaderRow(), c + 1);

        std::string uniqueName = baseName;
        std::string lower = ToLowerAscii(uniqueName);
        int suffix = 2;
        while (!usedLowerNames.insert(lower).second) {
            uniqueName = baseName + std::to_string(suffix++);
            lower = ToLowerAscii(uniqueName);
        }

        model.GetColumns().push_back(
            std::make_shared<Core::ListColumnModel>(c + 1, std::move(uniqueName)));
    }
}

std::string ListObjectSupport::TableStyleTypeToName(TableStyleType type)
{
    if (type == TableStyleType::None || type == TableStyleType::Custom) {
        return {};
    }

    for (const auto& entry : kBuiltInTableStyles) {
        if (entry.type == type) {
            return entry.name;
        }
    }

    return {};
}

TableStyleType ListObjectSupport::TableStyleTypeFromName(std::string_view name) noexcept
{
    if (name.empty()) {
        return TableStyleType::None;
    }

    for (const auto& entry : kBuiltInTableStyles) {
        if (name == entry.name) {
            return entry.type;
        }
    }

    return TableStyleType::Custom;
}

}}  // namespace Aspose::Cells_FOSS
