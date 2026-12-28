#include "aspose/cells_foss/Chart.h"

#include "aspose/cells_foss/core/ChartModel.h"

#include <utility>

namespace Aspose {
namespace Cells_FOSS {

Chart::Chart(std::shared_ptr<Core::ChartModel> model)
    : _model(std::move(model))
{
}

std::string Chart::GetName() const
{
    return _model->GetName();
}

ChartType Chart::GetChartType() const noexcept
{
    return _model->GetChartType();
}

int Chart::GetUpperLeftRow() const noexcept
{
    return _model->GetUpperLeftRow();
}

int Chart::GetUpperLeftColumn() const noexcept
{
    return _model->GetUpperLeftColumn();
}

int Chart::GetLowerRightRow() const noexcept
{
    return _model->GetLowerRightRow();
}

int Chart::GetLowerRightColumn() const noexcept
{
    return _model->GetLowerRightColumn();
}

std::int64_t Chart::GetExtentCx() const noexcept
{
    return _model->GetExtentCx();
}

std::int64_t Chart::GetExtentCy() const noexcept
{
    return _model->GetExtentCy();
}

}}  // namespace Aspose::Cells_FOSS
