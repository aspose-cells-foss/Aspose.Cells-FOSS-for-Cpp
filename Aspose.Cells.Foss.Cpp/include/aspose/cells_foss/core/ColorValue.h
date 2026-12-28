#pragma once

#include <cstdint>
#include <functional>
#include <optional>

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

/// <summary>
/// Represents color value.
/// </summary>
struct ColorValue {
public:
    /// <summary>
    /// Initializes a new instance of the ColorValue struct.
    /// </summary>
    ColorValue() noexcept = default;

    /// <summary>
    /// Initializes an RGB color value.
    /// </summary>
    ColorValue(std::uint8_t a, std::uint8_t r, std::uint8_t g, std::uint8_t b) noexcept;

    /// <summary>
    /// Creates a theme-based color value.
    /// </summary>
    static ColorValue FromTheme(int themeIndex,
                                std::optional<double> tint = std::nullopt) noexcept;

    /// <summary>
    /// Creates an indexed color value.
    /// </summary>
    static ColorValue FromIndexed(int indexed) noexcept;

    /// <summary>
    /// Gets the alpha component (0 = transparent, 255 = opaque).
    /// </summary>
    std::uint8_t GetA() const noexcept { return _a; }

    /// <summary>
    /// Gets the red component.
    /// </summary>
    std::uint8_t GetR() const noexcept { return _r; }

    /// <summary>
    /// Gets the green component.
    /// </summary>
    std::uint8_t GetG() const noexcept { return _g; }

    /// <summary>
    /// Gets the blue component.
    /// </summary>
    std::uint8_t GetB() const noexcept { return _b; }

    /// <summary>
    /// Gets or sets the theme color index, or nullopt if not a theme color.
    /// </summary>
    std::optional<int> GetThemeIndex() const noexcept { return _themeIndex; }
    void SetThemeIndex(std::optional<int> value) noexcept { _themeIndex = value; }

    /// <summary>
    /// Gets or sets the tint/shade modifier applied to a theme color.
    /// </summary>
    std::optional<double> GetTint() const noexcept { return _tint; }
    void SetTint(std::optional<double> value) noexcept { _tint = value; }

    /// <summary>
    /// Gets or sets the indexed color value, or nullopt if not an indexed color.
    /// </summary>
    std::optional<int> GetIndexed() const noexcept { return _indexed; }
    void SetIndexed(std::optional<int> value) noexcept { _indexed = value; }

    /// <summary>
    /// Returns true if no RGB, theme, or indexed color is set.
    /// </summary>
    bool IsEmpty() const noexcept
    {
        return !_themeIndex.has_value() && !_indexed.has_value()
            && _a == 0 && _r == 0 && _g == 0 && _b == 0;
    }

    /// <summary>
    /// Determines whether the specified value is equal to the current instance.
    /// </summary>
    bool Equals(const ColorValue& other) const noexcept;

    /// <summary>
    /// Returns a hash code for the current instance.
    /// </summary>
    int GetHashCode() const noexcept;

    friend bool operator==(const ColorValue& lhs, const ColorValue& rhs) noexcept
    {
        return lhs.Equals(rhs);
    }

    friend bool operator!=(const ColorValue& lhs, const ColorValue& rhs) noexcept
    {
        return !lhs.Equals(rhs);
    }

private:
    std::uint8_t _a = 0;
    std::uint8_t _r = 0;
    std::uint8_t _g = 0;
    std::uint8_t _b = 0;
    std::optional<int> _themeIndex;
    std::optional<double> _tint;
    std::optional<int> _indexed;
};

}}}  // namespace Aspose::Cells_FOSS::Core

namespace std {

template<>
struct hash<Aspose::Cells_FOSS::Core::ColorValue> {
    std::size_t operator()(const Aspose::Cells_FOSS::Core::ColorValue& cv) const noexcept
    {
        return static_cast<std::size_t>(cv.GetHashCode());
    }
};

}  // namespace std
