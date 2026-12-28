#include "aspose/cells_foss/core/CellAddress.h"

#include <algorithm>
#include <cstdint>
#include <stack>
#include <string>

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

CellAddress::CellAddress(int rowIndex, int columnIndex)
{
    if (rowIndex < 0)
        throw std::out_of_range("rowIndex is out of range.");
    if (columnIndex < 0)
        throw std::out_of_range("columnIndex is out of range.");
    _rowIndex = rowIndex;
    _columnIndex = columnIndex;
}

CellAddress CellAddress::Parse(std::string_view cellReference)
{
    if (cellReference.empty())
        throw std::invalid_argument("Cell reference must be non-empty.");

    auto isSpace = [](char ch) noexcept -> bool {
        return ch == ' ' || ch == '\t' || ch == '\n' || ch == '\r' || ch == '\f' || ch == '\v';
    };

    // Check that the view is not all whitespace (matches C# IsNullOrWhiteSpace).
    bool allWhitespace = true;
    for (char ch : cellReference)
    {
        if (!isSpace(ch))
        {
            allWhitespace = false;
            break;
        }
    }
    if (allWhitespace)
        throw std::invalid_argument("Cell reference must be non-empty.");

    // Trim leading and trailing whitespace only (matches C# Trim()).
    auto start = std::find_if_not(cellReference.begin(), cellReference.end(), isSpace);
    auto end = std::find_if_not(cellReference.rbegin(), cellReference.rend(), isSpace).base();
    if (start >= end)
        throw std::invalid_argument("Cell reference must be non-empty.");
    std::string reference(start, end);

    constexpr std::int64_t kMaxColumn = 16384;   // XFD
    constexpr std::int64_t kMaxRow = 1048576;

    std::size_t index = 0;
    std::int64_t column = 0;

    // Convert the A1 column prefix into a 1-based index using base-26 letters,
    // checking Excel's XFD limit inside the loop to prevent integer overflow.
    while (index < reference.size() && ((reference[index] >= 'A' && reference[index] <= 'Z') || (reference[index] >= 'a' && reference[index] <= 'z')))
    {
        char letter = reference[index];
        if (letter >= 'a' && letter <= 'z')
            letter = static_cast<char>(letter - 'a' + 'A');
        if (letter < 'A' || letter > 'Z')
            throw std::invalid_argument("Cell reference is invalid.");
        column = (column * 26) + (letter - 'A' + 1);
        if (column > kMaxColumn)
            throw std::invalid_argument("Cell reference is invalid.");
        index++;
    }

    if (column < 1 || index == reference.size())
        throw std::invalid_argument("Cell reference is invalid.");

    std::int64_t row = 0;
    while (index < reference.size() && reference[index] >= '0' && reference[index] <= '9')
    {
        row = (row * 10) + (reference[index] - '0');
        if (row > kMaxRow)
            throw std::invalid_argument("Cell reference is invalid.");
        index++;
    }

    if (index != reference.size() || row < 1)
        throw std::invalid_argument("Cell reference is invalid.");

    return CellAddress(static_cast<int>(row - 1), static_cast<int>(column - 1));
}

bool CellAddress::Equals(const CellAddress& other) const noexcept
{
    return _rowIndex == other._rowIndex && _columnIndex == other._columnIndex;
}

int CellAddress::GetHashCode() const noexcept
{
    return (_rowIndex * 397) ^ _columnIndex;
}

std::string CellAddress::ToString() const
{
    return ColumnIndexToName(_columnIndex) + std::to_string(_rowIndex + 1);
}

std::string CellAddress::ColumnIndexToName(int columnIndex)
{
    int index = columnIndex + 1;
    std::stack<char> characters;
    // Convert the zero-based column index back to Excel's repeated-letter form.
    while (index > 0)
    {
        index--;
        characters.push(static_cast<char>('A' + (index % 26)));
        index /= 26;
    }

    std::string result;
    result.reserve(characters.size());
    while (!characters.empty())
    {
        result.push_back(characters.top());
        characters.pop();
    }
    return result;
}

}}}  // namespace Aspose::Cells_FOSS::Core
