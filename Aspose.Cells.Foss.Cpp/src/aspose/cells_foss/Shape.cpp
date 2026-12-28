#include "aspose/cells_foss/Shape.h"
#include "XlsxWorkbookPictures.h"

#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/XmlElement.h"
#include "aspose/cells_foss/core/ShapeModel.h"

#include <utility>

namespace Aspose {
namespace Cells_FOSS {

Shape::Shape(std::shared_ptr<Core::ShapeModel> model)
    : _model(std::move(model))
{
}

std::string Shape::GetName() const
{
    return _model->GetName();
}

void Shape::SetName(std::string_view value)
{
    std::string newName(value);
    _model->SetName(newName);

    // Keep preserved raw shape XML in sync when a loaded shape is renamed.
    if (!_model->GetRawElementXml().empty()) {
        try {
            XmlElement root = XmlElement::Parse(_model->GetRawElementXml());
            const auto& xdrNs = XlsxWorkbookPictures::XdrNs;
            XmlElement nv = root.GetElement(xdrNs + "nvSpPr");
            if (nv.IsNull()) {
                nv = root.GetElement(xdrNs + "nvGrpSpPr");
            }
            if (nv.IsNull()) {
                nv = root.GetElement(xdrNs + "nvCxnSpPr");
            }
            if (!nv.IsNull()) {
                XmlElement cNvPr = nv.GetElement(xdrNs + "cNvPr");
                if (!cNvPr.IsNull()) {
                    cNvPr.SetAttribute("name", std::move(newName));
                    _model->SetRawElementXml(root.ToXmlString());
                }
            }
        } catch (...) {
            // Preserve existing raw XML if unparseable.
        }
    }
}

int Shape::GetUpperLeftRow() const noexcept
{
    return _model->GetUpperLeftRow();
}

void Shape::SetUpperLeftRow(int value)
{
    if (value < 0) {
        throw CellsException("UpperLeftRow must be non-negative.");
    }
    _model->SetUpperLeftRow(value);
}

int Shape::GetUpperLeftColumn() const noexcept
{
    return _model->GetUpperLeftColumn();
}

void Shape::SetUpperLeftColumn(int value)
{
    if (value < 0) {
        throw CellsException("UpperLeftColumn must be non-negative.");
    }
    _model->SetUpperLeftColumn(value);
}

int Shape::GetLowerRightRow() const noexcept
{
    return _model->GetLowerRightRow();
}

void Shape::SetLowerRightRow(int value)
{
    _model->SetLowerRightRow(value);
}

int Shape::GetLowerRightColumn() const noexcept
{
    return _model->GetLowerRightColumn();
}

void Shape::SetLowerRightColumn(int value)
{
    _model->SetLowerRightColumn(value);
}

std::string Shape::GetGeometryType() const
{
    return _model->GetGeometryType();
}

void Shape::SetGeometryType(std::string_view value)
{
    std::string geom = value.empty() ? std::string("rect") : std::string(value);
    _model->SetGeometryType(geom);

    // Keep preserved raw shape XML in sync when geometry is changed on a loaded shape.
    if (!_model->GetRawElementXml().empty()) {
        try {
            XmlElement root = XmlElement::Parse(_model->GetRawElementXml());
            XmlElement spPr = root.GetElement(XlsxWorkbookPictures::XdrNs + "spPr");
            if (!spPr.IsNull()) {
                XmlElement prstGeom = spPr.GetElement(XlsxWorkbookPictures::ANs + "prstGeom");
                if (!prstGeom.IsNull()) {
                    prstGeom.SetAttribute("prst", std::move(geom));
                    _model->SetRawElementXml(root.ToXmlString());
                }
            }
        } catch (...) {
            // Preserve existing raw XML if unparseable.
        }
    }
}

AutoShapeType Shape::GetAutoShapeType() const noexcept
{
    return XlsxWorkbookPictures::GeometryToAutoShapeType(_model->GetGeometryType());
}

void Shape::SetAutoShapeType(AutoShapeType value)
{
    SetGeometryType(XlsxWorkbookPictures::AutoShapeTypeToGeometry(value));
}

}}  // namespace Aspose::Cells_FOSS
