#include "aspose/cells_foss/Cell.h"

#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/DisplayTextFormatter.h"
#include "aspose/cells_foss/Style.h"
#include "aspose/cells_foss/Worksheet.h"
#include "aspose/cells_foss/Workbook.h"
#include "aspose/cells_foss/core/CellRecord.h"
#include "aspose/cells_foss/core/InvariantNumber.h"
#include "aspose/cells_foss/core/WorkbookModel.h"
#include "aspose/cells_foss/core/WorksheetModel.h"

#include <algorithm>
#include <cctype>
#include <string>
#include <string_view>

namespace Aspose {
namespace Cells_FOSS {

namespace {

std::string_view TrimAsciiWhitespace(std::string_view s) noexcept
{
    while (!s.empty() && std::isspace(static_cast<unsigned char>(s.front())) != 0) {
        s.remove_prefix(1);
    }
    while (!s.empty() && std::isspace(static_cast<unsigned char>(s.back())) != 0) {
        s.remove_suffix(1);
    }
    return s;
}

bool EqualsIgnoreCaseAscii(std::string_view a, std::string_view b) noexcept
{
    if (a.size() != b.size()) {
        return false;
    }
    for (std::size_t i = 0; i < a.size(); ++i) {
        if (std::tolower(static_cast<unsigned char>(a[i])) !=
            std::tolower(static_cast<unsigned char>(b[i]))) {
            return false;
        }
    }
    return true;
}

bool IsAsciiDigit(char ch) noexcept
{
    return ch >= '0' && ch <= '9';
}

bool TryParseDoubleAllowThousands(std::string_view input, double& outValue) noexcept
{
    const std::string_view trimmed = TrimAsciiWhitespace(input);
    if (trimmed.empty()) {
        return false;
    }

    if (trimmed.find(',') == std::string_view::npos) {
        return Core::InvariantNumber::TryParseDouble(trimmed, outValue);
    }

    // Validate well-formed ASCII thousands grouping before any decimal point or exponent:
    // [+-]?\d{1,3}(,\d{3})+(\.\d*)?([eE][+-]?\d+)?
    std::size_t pos = 0;
    std::string cleaned;
    cleaned.reserve(trimmed.size());

    if (trimmed[pos] == '+' || trimmed[pos] == '-') {
        cleaned.push_back(trimmed[pos]);
        ++pos;
    }

    std::size_t firstGroupDigits = 0;
    while (pos < trimmed.size() && IsAsciiDigit(trimmed[pos])) {
        cleaned.push_back(trimmed[pos]);
        ++pos;
        ++firstGroupDigits;
    }
    if (firstGroupDigits == 0 || firstGroupDigits > 3) {
        return false;
    }

    bool sawComma = false;
    while (pos < trimmed.size() && trimmed[pos] == ',') {
        sawComma = true;
        ++pos;
        std::size_t groupDigits = 0;
        while (pos < trimmed.size() && IsAsciiDigit(trimmed[pos])) {
            cleaned.push_back(trimmed[pos]);
            ++pos;
            ++groupDigits;
        }
        if (groupDigits != 3) {
            return false;
        }
    }
    if (!sawComma) {
        return false;
    }

    // Reject any remaining commas in the fractional or exponent portion.
    const std::string_view tail = trimmed.substr(pos);
    if (tail.find(',') != std::string_view::npos) {
        return false;
    }
    cleaned.append(tail);

    return Core::InvariantNumber::TryParseDouble(cleaned, outValue);
}

bool IsLeapYear(int year) noexcept
{
    return (year % 4 == 0 && year % 100 != 0) || (year % 400 == 0);
}

int DaysInMonth(int year, int month) noexcept
{
    static constexpr int kDays[12] = {31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31};
    if (month < 1 || month > 12) {
        return 0;
    }
    if (month == 2 && IsLeapYear(year)) {
        return 29;
    }
    return kDays[month - 1];
}

bool ParseUnsignedDigits(std::string_view s, std::size_t& pos,
                         std::size_t minDigits, std::size_t maxDigits,
                         int& outValue) noexcept
{
    std::size_t count = 0;
    int value = 0;
    while (pos < s.size() && count < maxDigits && IsAsciiDigit(s[pos])) {
        value = value * 10 + (s[pos] - '0');
        ++pos;
        ++count;
    }
    if (count < minDigits) {
        return false;
    }
    outValue = value;
    return true;
}

bool ParseOptionalTimePart(std::string_view s, std::size_t& pos,
                           int& hour, int& minute, int& second) noexcept
{
    hour = 0;
    minute = 0;
    second = 0;
    if (pos == s.size()) {
        return true;
    }
    if (s[pos] != ' ' && s[pos] != 'T' && s[pos] != 't') {
        return false;
    }
    ++pos;
    if (!ParseUnsignedDigits(s, pos, 1, 2, hour)) {
        return false;
    }
    if (pos >= s.size() || s[pos] != ':') {
        return false;
    }
    ++pos;
    if (!ParseUnsignedDigits(s, pos, 2, 2, minute)) {
        return false;
    }
    if (pos < s.size()) {
        if (s[pos] != ':') {
            return false;
        }
        ++pos;
        if (!ParseUnsignedDigits(s, pos, 2, 2, second)) {
            return false;
        }
    }
    if (pos != s.size()) {
        return false;
    }
    return hour >= 0 && hour <= 23 && minute >= 0 && minute <= 59 && second >= 0 && second <= 59;
}

bool TryParseInvariantDateTime(std::string_view input, DateTime& outDateTime)
{
    const std::string_view s = TrimAsciiWhitespace(input);
    if (s.size() < 8) {
        return false;
    }

    int year = 0;
    int month = 0;
    int day = 0;
    int hour = 0;
    int minute = 0;
    int second = 0;

    // Try YYYY-MM-DD[...] or YYYY/MM/DD[...]
    if (s.size() >= 10 &&
        IsAsciiDigit(s[0]) && IsAsciiDigit(s[1]) &&
        IsAsciiDigit(s[2]) && IsAsciiDigit(s[3]) &&
        (s[4] == '-' || s[4] == '/')) {
        const char sep = s[4];
        std::size_t pos = 0;
        if (ParseUnsignedDigits(s, pos, 4, 4, year) &&
            pos < s.size() && s[pos++] == sep &&
            ParseUnsignedDigits(s, pos, 1, 2, month) &&
            pos < s.size() && s[pos++] == sep &&
            ParseUnsignedDigits(s, pos, 1, 2, day) &&
            ParseOptionalTimePart(s, pos, hour, minute, second)) {
            if (year >= 1 && year <= 9999 &&
                month >= 1 && month <= 12 &&
                day >= 1 && day <= DaysInMonth(year, month)) {
                outDateTime = DateTime(year, month, day, hour, minute, second);
                return true;
            }
        }
        return false;
    }

    // Try M/D/YYYY[...]
    {
        std::size_t pos = 0;
        if (ParseUnsignedDigits(s, pos, 1, 2, month) &&
            pos < s.size() && s[pos++] == '/' &&
            ParseUnsignedDigits(s, pos, 1, 2, day) &&
            pos < s.size() && s[pos++] == '/' &&
            ParseUnsignedDigits(s, pos, 4, 4, year) &&
            ParseOptionalTimePart(s, pos, hour, minute, second)) {
            if (year >= 1 && year <= 9999 &&
                month >= 1 && month <= 12 &&
                day >= 1 && day <= DaysInMonth(year, month)) {
                outDateTime = DateTime(year, month, day, hour, minute, second);
                return true;
            }
        }
    }

    return false;
}

}  // namespace

Cell::Cell(Worksheet& worksheet, const Core::CellAddress& address)
    : _worksheet(worksheet)
    , _address(address)
{
}

int Cell::GetRow() const noexcept
{
    return _address.GetRowIndex();
}

int Cell::GetColumn() const noexcept
{
    return _address.GetColumnIndex();
}

std::optional<std::reference_wrapper<Core::CellRecord>> Cell::TryGetRecord()
{
    auto& cells = _worksheet.GetModel().GetCells();
    auto it = cells.find(_address);
    if (it != cells.end())
    {
        return std::ref(it->second);
    }
    return std::nullopt;
}

std::optional<std::reference_wrapper<const Core::CellRecord>> Cell::TryGetRecord() const
{
    const auto& cells = _worksheet.GetModel().GetCells();
    auto it = cells.find(_address);
    if (it != cells.end())
    {
        return std::cref(it->second);
    }
    return std::nullopt;
}

Core::CellRecord& Cell::GetOrCreateRecord()
{
    auto& cells = _worksheet.GetModel().GetCells();
    auto it = cells.find(_address);
    if (it != cells.end())
    {
        return it->second;
    }

    Core::CellRecord record;
    record.SetStyle(_worksheet.GetWorkbook().GetModel().GetDefaultStyle().Clone());
    auto [ins, inserted] = cells.emplace(_address, std::move(record));
    (void)inserted;
    return ins->second;
}

CellValue Cell::GetValue() const
{
    auto rec = TryGetRecord();
    if (!rec.has_value())
    {
        return CellValue{};
    }
    return rec.value().get().GetValue();
}

void Cell::SetValue(const CellValue& value)
{
    if (value.IsEmpty())
    {
        ClearValue();
        return;
    }

    if (value.IsString())
    {
        PutValue(value.AsString());
        return;
    }
    if (value.IsBool())
    {
        PutValue(value.AsBool());
        return;
    }
    if (value.IsDateTime())
    {
        PutValue(value.AsDateTime());
        return;
    }
    if (value.IsInteger())
    {
        PutValue(value.AsInteger());
        return;
    }
    if (value.IsDouble())
    {
        PutValue(value.AsDouble());
        return;
    }

    // All CellValue variant states are covered above; reach here only if the
    // variant is in an unexpected state, which should not happen.
    ClearValue();
}

std::string Cell::GetStringValue() const
{
    auto rec = TryGetRecord();
    if (!rec.has_value())
    {
        return std::string{};
    }
    const auto& record = rec.value().get();
    if (record.GetKind() == Core::CellValueKind::Error && record.GetValue().IsString())
    {
        return record.GetValue().AsString();
    }
    return DisplayTextFormatter::FormatStringValue(record.GetValue());
}

std::string Cell::GetDisplayStringValue() const
{
    auto rec = TryGetRecord();
    if (rec.has_value() &&
        rec.value().get().GetKind() == Core::CellValueKind::Error &&
        rec.value().get().GetValue().IsString())
    {
        return rec.value().get().GetValue().AsString();
    }
    const Core::StyleValue& style = rec.has_value()
        ? rec.value().get().GetStyle()
        : _worksheet.GetWorkbook().GetModel().GetDefaultStyle();
    const CellValue empty;
    const CellValue& value = rec.has_value() ? rec.value().get().GetValue() : empty;
    return DisplayTextFormatter::FormatDisplayValue(
        value,
        style,
        _worksheet.GetWorkbook().GetModel().GetSettings().GetDisplayCulture());
}

std::string Cell::GetFormula() const
{
    auto rec = TryGetRecord();
    if (!rec.has_value() || rec.value().get().GetFormula().empty())
    {
        return std::string{};
    }

    return "=" + rec.value().get().GetFormula();
}

void Cell::SetFormula(std::string_view value)
{
    auto& record = GetOrCreateRecord();
    std::string normalized = NormalizeFormula(value);
    record.SetFormula(std::move(normalized));
    if (record.GetFormula().empty())
    {
        if (record.GetValue().IsEmpty())
        {
            record.SetKind(Core::CellValueKind::Blank);
        }

        return;
    }

    record.SetKind(Core::CellValueKind::Formula);
}

CellValueType Cell::GetType() const
{
    auto rec = TryGetRecord();
    if (!rec.has_value())
    {
        return CellValueType::IsNull;
    }

    const auto& record = rec.value().get();

    if (!record.GetFormula().empty())
    {
        return CellValueType::IsUnknown;
    }

    switch (record.GetKind())
    {
        case Core::CellValueKind::String:
            return CellValueType::IsString;
        case Core::CellValueKind::Number:
            return CellValueType::IsNumeric;
        case Core::CellValueKind::Boolean:
            return CellValueType::IsBool;
        case Core::CellValueKind::DateTime:
            return CellValueType::IsDateTime;
        case Core::CellValueKind::Error:
            return CellValueType::IsError;
        case Core::CellValueKind::Formula:
            return CellValueType::IsUnknown;
        default:
            return CellValueType::IsNull;
    }
}

void Cell::PutValue(const char* value)
{
    SetScalar(CellValue(std::string(value == nullptr ? "" : value)), Core::CellValueKind::String);
}

void Cell::PutValue(std::string_view value)
{
    SetScalar(CellValue(std::string(value)), Core::CellValueKind::String);
}

void Cell::PutValue(std::string_view value, bool isConverted)
{
    PutValue(value, isConverted, true);
}

void Cell::PutValue(std::string_view value, bool isConverted, bool setStyle)
{
    (void)setStyle;
    if (!isConverted)
    {
        PutValue(value);
        return;
    }

    int intValue = 0;
    if (Core::InvariantNumber::TryParseInt(value, intValue))
    {
        PutValue(intValue);
        return;
    }

    double doubleValue = 0.0;
    if (TryParseDoubleAllowThousands(value, doubleValue))
    {
        PutValue(doubleValue);
        return;
    }

    const std::string_view trimmed = TrimAsciiWhitespace(value);
    if (EqualsIgnoreCaseAscii(trimmed, "true"))
    {
        PutValue(true);
        return;
    }
    if (EqualsIgnoreCaseAscii(trimmed, "false"))
    {
        PutValue(false);
        return;
    }

    DateTime dateTimeValue;
    if (TryParseInvariantDateTime(trimmed, dateTimeValue))
    {
        PutValue(dateTimeValue);
        return;
    }

    PutValue(value);
}

void Cell::PutValue(const char* value, bool isConverted)
{
    PutValue(value, isConverted, true);
}

void Cell::PutValue(const char* value, bool isConverted, bool setStyle)
{
    if (value == nullptr)
    {
        throw CellsException("value must not be null.");
    }
    PutValue(std::string_view(value), isConverted, setStyle);
}

void Cell::PutValue(int value)
{
    SetScalar(CellValue(value), Core::CellValueKind::Number);
}

void Cell::PutValue(double value)
{
    SetScalar(CellValue(value), Core::CellValueKind::Number);
}

void Cell::PutValue(bool value)
{
    SetScalar(CellValue(value), Core::CellValueKind::Boolean);
}

void Cell::PutValue(const DateTime& value)
{
    SetScalar(CellValue(value), Core::CellValueKind::DateTime);
}

Style Cell::GetStyle() const
{
    auto rec = TryGetRecord();
    const Core::StyleValue& coreStyle = rec.has_value()
        ? rec.value().get().GetStyle()
        : _worksheet.GetWorkbook().GetModel().GetDefaultStyle();
    return Style::FromCore(coreStyle.Clone());
}

Style Cell::GetStyle(bool checkBorders) const
{
    (void)checkBorders;
    return GetStyle();
}

void Cell::SetStyle(const Style& style)
{
    GetOrCreateRecord().SetStyle(style.ToCore());
}

void Cell::SetStyle(const Style& style, bool explicitFlag)
{
    (void)explicitFlag;
    SetStyle(style);
}

void Cell::SetStyle(const Style& style, const StyleFlag& flag)
{
    if (flag.GetAll())
    {
        SetStyle(style);
        return;
    }

    Style target = GetStyle();

    if (flag.GetNumberFormat())
    {
        target.SetNumber(style.GetNumber());
        target.SetCustom(style.GetCustom());
    }

    if (flag.GetCellShading())
    {
        target.SetPattern(style.GetPattern());
        target.SetForegroundColor(style.GetForegroundColor());
        target.SetBackgroundColor(style.GetBackgroundColor());
    }

    if (flag.GetFont())
    {
        target.GetFont().SetName(style.GetFont().GetName());
        target.GetFont().SetSize(style.GetFont().GetSize());
        target.GetFont().SetIsBold(style.GetFont().GetIsBold());
        target.GetFont().SetIsItalic(style.GetFont().GetIsItalic());
        target.GetFont().SetUnderlineType(style.GetFont().GetUnderlineType());
        target.GetFont().SetIsStrikeout(style.GetFont().GetIsStrikeout());
        target.GetFont().SetColor(style.GetFont().GetColor());
    }
    else
    {
        if (flag.GetFontName())
        {
            target.GetFont().SetName(style.GetFont().GetName());
        }
        if (flag.GetFontSize())
        {
            target.GetFont().SetSize(style.GetFont().GetSize());
        }
        if (flag.GetFontBold())
        {
            target.GetFont().SetIsBold(style.GetFont().GetIsBold());
        }
        if (flag.GetFontItalic())
        {
            target.GetFont().SetIsItalic(style.GetFont().GetIsItalic());
        }
        if (flag.GetFontUnderline())
        {
            target.GetFont().SetUnderlineType(style.GetFont().GetUnderlineType());
        }
        if (flag.GetFontStrike())
        {
            target.GetFont().SetIsStrikeout(style.GetFont().GetIsStrikeout());
        }
        if (flag.GetFontColor())
        {
            target.GetFont().SetColor(style.GetFont().GetColor());
        }
    }

    if (flag.GetBorders())
    {
        target.GetBorders().SetLeft(style.GetBorders().GetLeft().Clone());
        target.GetBorders().SetRight(style.GetBorders().GetRight().Clone());
        target.GetBorders().SetTop(style.GetBorders().GetTop().Clone());
        target.GetBorders().SetBottom(style.GetBorders().GetBottom().Clone());
        target.GetBorders().SetDiagonal(style.GetBorders().GetDiagonal().Clone());
        target.GetBorders().SetDiagonalUp(style.GetBorders().GetDiagonalUp());
        target.GetBorders().SetDiagonalDown(style.GetBorders().GetDiagonalDown());
    }
    else
    {
        if (flag.GetLeftBorder())
        {
            target.GetBorders().SetLeft(style.GetBorders().GetLeft().Clone());
        }
        if (flag.GetRightBorder())
        {
            target.GetBorders().SetRight(style.GetBorders().GetRight().Clone());
        }
        if (flag.GetTopBorder())
        {
            target.GetBorders().SetTop(style.GetBorders().GetTop().Clone());
        }
        if (flag.GetBottomBorder())
        {
            target.GetBorders().SetBottom(style.GetBorders().GetBottom().Clone());
        }
        if (flag.GetDiagonalUpBorder())
        {
            target.GetBorders().SetDiagonal(style.GetBorders().GetDiagonal().Clone());
            target.GetBorders().SetDiagonalUp(style.GetBorders().GetDiagonalUp());
        }
        if (flag.GetDiagonalDownBorder())
        {
            target.GetBorders().SetDiagonal(style.GetBorders().GetDiagonal().Clone());
            target.GetBorders().SetDiagonalDown(style.GetBorders().GetDiagonalDown());
        }
    }

    if (flag.GetAlignments())
    {
        target.SetHorizontalAlignment(style.GetHorizontalAlignment());
        target.SetVerticalAlignment(style.GetVerticalAlignment());
        target.SetWrapText(style.GetWrapText());
        target.SetIndentLevel(style.GetIndentLevel());
        target.SetTextRotation(style.GetTextRotation());
        target.SetReadingOrder(style.GetReadingOrder());
        target.SetRelativeIndent(style.GetRelativeIndent());
        target.SetShrinkToFit(style.GetShrinkToFit());
    }
    else
    {
        if (flag.GetHorizontalAlignment())
        {
            target.SetHorizontalAlignment(style.GetHorizontalAlignment());
        }
        if (flag.GetIndent())
        {
            target.SetIndentLevel(style.GetIndentLevel());
        }
        if (flag.GetVerticalAlignment())
        {
            target.SetVerticalAlignment(style.GetVerticalAlignment());
        }
        if (flag.GetWrapText())
        {
            target.SetWrapText(style.GetWrapText());
        }
        if (flag.GetRotation())
        {
            target.SetTextRotation(style.GetTextRotation());
        }
        if (flag.GetTextDirection())
        {
            target.SetReadingOrder(style.GetReadingOrder());
        }
        if (flag.GetShrinkToFit())
        {
            target.SetShrinkToFit(style.GetShrinkToFit());
        }
    }

    if (flag.GetLocked())
    {
        target.SetIsLocked(style.GetIsLocked());
    }

    if (flag.GetHidden())
    {
        target.SetIsHidden(style.GetIsHidden());
    }

    if (flag.GetQuotePrefix())
    {
        target.SetQuotePrefix(style.GetQuotePrefix());
    }

    SetStyle(target);
}

void Cell::SetScalar(const CellValue& value, Core::CellValueKind kind)
{
    auto& record = GetOrCreateRecord();
    record.SetValue(value);
    record.SetKind(kind);
    record.SetFormula(std::string{});
}

void Cell::ClearValue()
{
    auto& record = GetOrCreateRecord();
    record.SetValue(CellValue{});
    record.SetFormula(std::string{});
    record.SetKind(Core::CellValueKind::Blank);
}

std::string Cell::NormalizeFormula(std::string_view value)
{
    if (std::all_of(value.begin(), value.end(),
                    [](unsigned char ch) { return std::isspace(ch) != 0; }))
    {
        return std::string{};
    }

    if (!value.empty() && value[0] == '=')
    {
        return std::string(value.substr(1));
    }

    return std::string(value);
}

}}  // namespace Aspose::Cells_FOSS
