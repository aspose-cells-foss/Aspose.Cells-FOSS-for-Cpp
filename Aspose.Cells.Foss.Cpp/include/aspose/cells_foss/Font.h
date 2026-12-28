#pragma once

#include "aspose/cells_foss/Color.h"
#include "aspose/cells_foss/FontUnderlineType.h"

#include <cstdint>
#include <string>

namespace Aspose {
namespace Cells_FOSS {

/// <summary>
/// Represents font.
/// </summary>
class Font {
public:
    /// <summary>
    /// Initializes a new instance of the <see cref="Font"/> class.
    /// </summary>
    Font() = default;

    /// <summary>
    /// Gets or sets the name.
    /// </summary>
    const std::string& GetName() const { return _name; }

    /// <summary>
    /// Sets the name.
    /// </summary>
    void SetName(const std::string& value) { _name = value; }

    /// <summary>
    /// Gets or sets the size.
    /// </summary>
    double GetSize() const noexcept { return _size; }

    /// <summary>
    /// Sets the size.
    /// </summary>
    void SetSize(double value) noexcept { _size = value; }

    /// <summary>
    /// Gets or sets the font size (Aspose-compatible property name).
    /// </summary>
    double GetDoubleSize() const noexcept { return _size; }
    void SetDoubleSize(double value) noexcept { _size = value; }

    /// <summary>
    /// Gets or sets a value indicating whether bold.
    /// </summary>
    bool GetBold() const noexcept { return _bold; }

    /// <summary>
    /// Sets a value indicating whether bold.
    /// </summary>
    void SetBold(bool value) noexcept { _bold = value; }

    /// <summary>
    /// Gets or sets a value indicating whether bold (Aspose-compatible property name).
    /// </summary>
    bool GetIsBold() const noexcept { return _bold; }
    void SetIsBold(bool value) noexcept { _bold = value; }

    /// <summary>
    /// Gets or sets a value indicating whether italic.
    /// </summary>
    bool GetItalic() const noexcept { return _italic; }

    /// <summary>
    /// Sets a value indicating whether italic.
    /// </summary>
    void SetItalic(bool value) noexcept { _italic = value; }

    /// <summary>
    /// Gets or sets a value indicating whether italic (Aspose-compatible property name).
    /// </summary>
    bool GetIsItalic() const noexcept { return _italic; }
    void SetIsItalic(bool value) noexcept { _italic = value; }

    /// <summary>
    /// Gets a value indicating whether underline is enabled (legacy boolean accessor).
    /// </summary>
    bool GetUnderline() const noexcept { return _underline != FontUnderlineType::None; }

    /// <summary>
    /// Sets whether underline is enabled without downgrading an existing non-single underline type.
    /// </summary>
    void SetUnderline(bool value) noexcept
    {
        if (!value) {
            _underline = FontUnderlineType::None;
        } else if (_underline == FontUnderlineType::None) {
            _underline = FontUnderlineType::Single;
        }
    }

    /// <summary>
    /// Gets or sets the font underline type.
    /// </summary>
    FontUnderlineType GetUnderlineType() const noexcept { return _underline; }
    void SetUnderlineType(FontUnderlineType value) noexcept { _underline = value; }

    /// <summary>
    /// Gets or sets a value indicating whether strike through.
    /// </summary>
    bool GetStrikeThrough() const noexcept { return _strikeThrough; }

    /// <summary>
    /// Sets a value indicating whether strike through.
    /// </summary>
    void SetStrikeThrough(bool value) noexcept { _strikeThrough = value; }

    /// <summary>
    /// Gets or sets a value indicating whether single strikeout (Aspose-compatible property name).
    /// </summary>
    bool GetIsStrikeout() const noexcept { return _strikeThrough; }
    void SetIsStrikeout(bool value) noexcept { _strikeThrough = value; }

    /// <summary>
    /// Gets or sets the color.
    /// </summary>
    const Color& GetColor() const noexcept { return _color; }

    /// <summary>
    /// Sets the color.
    /// </summary>
    void SetColor(const Color& value) noexcept { _color = value; }

    /// <summary>
    /// Gets or sets the color as a 32-bit ARGB value.
    /// </summary>
    int GetArgbColor() const noexcept
    {
        const std::uint32_t argb =
            (static_cast<std::uint32_t>(_color.GetA()) << 24) |
            (static_cast<std::uint32_t>(_color.GetR()) << 16) |
            (static_cast<std::uint32_t>(_color.GetG()) << 8) |
            static_cast<std::uint32_t>(_color.GetB());
        return static_cast<int>(argb);
    }

    void SetArgbColor(int value) noexcept
    {
        const std::uint32_t argb = static_cast<std::uint32_t>(value);
        _color = Color::FromArgb(
            static_cast<int>((argb >> 24) & 0xFFu),
            static_cast<int>((argb >> 16) & 0xFFu),
            static_cast<int>((argb >> 8) & 0xFFu),
            static_cast<int>(argb & 0xFFu));
    }

    /// <summary>
    /// Checks whether this font equals another font instance.
    /// </summary>
    bool Equals(const Font& other) const noexcept;

    /// <summary>
    /// Returns a hash code for this font instance.
    /// </summary>
    int GetHashCode() const noexcept;

    /// <summary>
    /// Returns a string representation of this font instance.
    /// </summary>
    std::string ToString() const;

    /// <summary>
    /// Creates a copy of the current instance.
    /// </summary>
    /// <returns>The font.</returns>
    Font Clone() const;

    friend bool operator==(const Font& lhs, const Font& rhs) noexcept
    {
        return lhs.Equals(rhs);
    }

    friend bool operator!=(const Font& lhs, const Font& rhs) noexcept
    {
        return !lhs.Equals(rhs);
    }

private:
    std::string _name = "Calibri";
    double _size = 11.0;
    bool _bold = false;
    bool _italic = false;
    FontUnderlineType _underline = FontUnderlineType::None;
    bool _strikeThrough = false;
    Color _color = Color::Empty();
};

}}  // namespace Aspose::Cells_FOSS
