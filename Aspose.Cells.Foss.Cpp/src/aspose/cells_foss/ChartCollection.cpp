#include "aspose/cells_foss/ChartCollection.h"
#include "ChartXmlTemplates.h"

#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/core/ChartModel.h"

#include <cctype>
#include <string>
#include <utility>

namespace Aspose {
namespace Cells_FOSS {

namespace {

bool IsBlank(std::string_view value) noexcept
{
    for (char ch : value) {
        if (!std::isspace(static_cast<unsigned char>(ch))) {
            return false;
        }
    }
    return true;
}

}  // namespace

ChartCollection::ChartCollection(std::vector<std::shared_ptr<Core::ChartModel>>& models)
    : _models(models)
{
}

int ChartCollection::GetCount() const noexcept
{
    return static_cast<int>(_models.size());
}

Chart ChartCollection::operator[](int index) const
{
    if (index < 0 || index >= static_cast<int>(_models.size())) {
        throw CellsException(
            "Chart index " + std::to_string(index) +
            " is out of range. The worksheet contains " +
            std::to_string(_models.size()) + " chart(s).");
    }
    return Chart(_models[static_cast<std::size_t>(index)]);
}

int ChartCollection::Add(
    ChartType type,
    std::string_view dataRange,
    int upperLeftRow,
    int upperLeftColumn,
    int lowerRightRow,
    int lowerRightColumn)
{
    if (!ChartXmlTemplates::IsSupported(type)) {
        // Throws UnsupportedFeatureException with canonical message.
        (void)ChartXmlTemplates::Build(type, dataRange, {});
    }

    if (IsBlank(dataRange)) {
        throw CellsException("Chart dataRange must be non-empty.");
    }
    if (upperLeftRow < 0) {
        throw CellsException("upperLeftRow must be non-negative.");
    }
    if (upperLeftColumn < 0) {
        throw CellsException("upperLeftColumn must be non-negative.");
    }
    if (lowerRightRow < upperLeftRow) {
        throw CellsException("lowerRightRow must be >= upperLeftRow.");
    }
    if (lowerRightColumn < upperLeftColumn) {
        throw CellsException("lowerRightColumn must be >= upperLeftColumn.");
    }

    const int chartId = static_cast<int>(_models.size()) + 1;
    const std::string chartName = "Chart " + std::to_string(chartId);
    std::string rawXml = ChartXmlTemplates::Build(type, dataRange, chartName);

    auto model = std::make_shared<Core::ChartModel>();
    model->SetName(chartName);
    model->SetChartType(type);
    model->SetUpperLeftRow(upperLeftRow);
    model->SetUpperLeftColumn(upperLeftColumn);
    model->SetLowerRightRow(lowerRightRow);
    model->SetLowerRightColumn(lowerRightColumn);
    model->SetRawChartXml(std::move(rawXml));
    _models.push_back(std::move(model));
    return static_cast<int>(_models.size()) - 1;
}

void ChartCollection::RemoveAt(int index)
{
    if (index < 0 || index >= static_cast<int>(_models.size())) {
        throw CellsException("Chart index " + std::to_string(index) + " is out of range.");
    }
    _models.erase(_models.begin() + index);
}

void ChartCollection::Clear() noexcept
{
    _models.clear();
}

}}  // namespace Aspose::Cells_FOSS
