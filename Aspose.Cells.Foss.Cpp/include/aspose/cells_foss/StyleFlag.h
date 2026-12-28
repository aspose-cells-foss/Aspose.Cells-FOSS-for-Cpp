#pragma once

namespace Aspose {
namespace Cells_FOSS {

/// <summary>
/// Represents flags which indicate applied formatting properties.
/// </summary>
class StyleFlag {
public:
    StyleFlag() noexcept = default;

    bool GetAlignments() const noexcept { return _alignments; }
    void SetAlignments(bool value) noexcept { _alignments = value; }

    bool GetAll() const noexcept { return _all; }
    void SetAll(bool value) noexcept { _all = value; }

    bool GetBorders() const noexcept { return _borders; }
    void SetBorders(bool value) noexcept { _borders = value; }

    bool GetBottomBorder() const noexcept { return _bottomBorder; }
    void SetBottomBorder(bool value) noexcept { _bottomBorder = value; }

    bool GetCellShading() const noexcept { return _cellShading; }
    void SetCellShading(bool value) noexcept { _cellShading = value; }

    bool GetDiagonalDownBorder() const noexcept { return _diagonalDownBorder; }
    void SetDiagonalDownBorder(bool value) noexcept { _diagonalDownBorder = value; }

    bool GetDiagonalUpBorder() const noexcept { return _diagonalUpBorder; }
    void SetDiagonalUpBorder(bool value) noexcept { _diagonalUpBorder = value; }

    bool GetFont() const noexcept { return _font; }
    void SetFont(bool value) noexcept { _font = value; }

    bool GetFontBold() const noexcept { return _fontBold; }
    void SetFontBold(bool value) noexcept { _fontBold = value; }

    bool GetFontColor() const noexcept { return _fontColor; }
    void SetFontColor(bool value) noexcept { _fontColor = value; }

    bool GetFontItalic() const noexcept { return _fontItalic; }
    void SetFontItalic(bool value) noexcept { _fontItalic = value; }

    bool GetFontName() const noexcept { return _fontName; }
    void SetFontName(bool value) noexcept { _fontName = value; }

    bool GetFontSize() const noexcept { return _fontSize; }
    void SetFontSize(bool value) noexcept { _fontSize = value; }

    bool GetFontStrike() const noexcept { return _fontStrike; }
    void SetFontStrike(bool value) noexcept { _fontStrike = value; }

    bool GetFontUnderline() const noexcept { return _fontUnderline; }
    void SetFontUnderline(bool value) noexcept { _fontUnderline = value; }

    bool GetHorizontalAlignment() const noexcept { return _horizontalAlignment; }
    void SetHorizontalAlignment(bool value) noexcept { _horizontalAlignment = value; }

    bool GetHidden() const noexcept { return _hidden; }
    void SetHidden(bool value) noexcept { _hidden = value; }

    bool GetIndent() const noexcept { return _indent; }
    void SetIndent(bool value) noexcept { _indent = value; }

    bool GetLeftBorder() const noexcept { return _leftBorder; }
    void SetLeftBorder(bool value) noexcept { _leftBorder = value; }

    bool GetLocked() const noexcept { return _locked; }
    void SetLocked(bool value) noexcept { _locked = value; }

    bool GetNumberFormat() const noexcept { return _numberFormat; }
    void SetNumberFormat(bool value) noexcept { _numberFormat = value; }

    bool GetQuotePrefix() const noexcept { return _quotePrefix; }
    void SetQuotePrefix(bool value) noexcept { _quotePrefix = value; }

    bool GetRightBorder() const noexcept { return _rightBorder; }
    void SetRightBorder(bool value) noexcept { _rightBorder = value; }

    bool GetRotation() const noexcept { return _rotation; }
    void SetRotation(bool value) noexcept { _rotation = value; }

    bool GetShrinkToFit() const noexcept { return _shrinkToFit; }
    void SetShrinkToFit(bool value) noexcept { _shrinkToFit = value; }

    bool GetTextDirection() const noexcept { return _textDirection; }
    void SetTextDirection(bool value) noexcept { _textDirection = value; }

    bool GetTopBorder() const noexcept { return _topBorder; }
    void SetTopBorder(bool value) noexcept { _topBorder = value; }

    bool GetVerticalAlignment() const noexcept { return _verticalAlignment; }
    void SetVerticalAlignment(bool value) noexcept { _verticalAlignment = value; }

    bool GetWrapText() const noexcept { return _wrapText; }
    void SetWrapText(bool value) noexcept { _wrapText = value; }

private:
    bool _alignments = false;
    bool _all = false;
    bool _borders = false;
    bool _bottomBorder = false;
    bool _cellShading = false;
    bool _diagonalDownBorder = false;
    bool _diagonalUpBorder = false;
    bool _font = false;
    bool _fontBold = false;
    bool _fontColor = false;
    bool _fontItalic = false;
    bool _fontName = false;
    bool _fontSize = false;
    bool _fontStrike = false;
    bool _fontUnderline = false;
    bool _horizontalAlignment = false;
    bool _hidden = false;
    bool _indent = false;
    bool _leftBorder = false;
    bool _locked = false;
    bool _numberFormat = false;
    bool _quotePrefix = false;
    bool _rightBorder = false;
    bool _rotation = false;
    bool _shrinkToFit = false;
    bool _textDirection = false;
    bool _topBorder = false;
    bool _verticalAlignment = false;
    bool _wrapText = false;
};

}}  // namespace Aspose::Cells_FOSS
