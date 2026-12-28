#include "aspose/cells_foss/ListColumn.h"

#include "aspose/cells_foss/CellsException.h"
#include "aspose/cells_foss/core/ListColumnModel.h"

#include <string>
#include <utility>

namespace Aspose {
namespace Cells_FOSS {

namespace {

TotalsCalculation TotalsCalculationFromString(std::string_view value) noexcept
{
    if (value == "sum") return TotalsCalculation::Sum;
    if (value == "count") return TotalsCalculation::Count;
    if (value == "average") return TotalsCalculation::Average;
    if (value == "max") return TotalsCalculation::Max;
    if (value == "min") return TotalsCalculation::Min;
    if (value == "stdDev") return TotalsCalculation::StdDev;
    if (value == "var") return TotalsCalculation::Var;
    if (value == "countNums") return TotalsCalculation::CountNums;
    if (value == "custom") return TotalsCalculation::Custom;
    return TotalsCalculation::None;
}

std::string TotalsCalculationToString(TotalsCalculation value)
{
    switch (value) {
    case TotalsCalculation::Sum: return "sum";
    case TotalsCalculation::Count: return "count";
    case TotalsCalculation::Average: return "average";
    case TotalsCalculation::Max: return "max";
    case TotalsCalculation::Min: return "min";
    case TotalsCalculation::StdDev: return "stdDev";
    case TotalsCalculation::Var: return "var";
    case TotalsCalculation::CountNums: return "countNums";
    case TotalsCalculation::Custom: return "custom";
    default: return "none";
    }
}

}  // namespace

ListColumn::ListColumn(std::shared_ptr<Core::ListColumnModel> model)
    : _model(std::move(model))
{
}

std::string ListColumn::GetName() const
{
    return _model->GetName();
}

void ListColumn::SetName(std::string_view value)
{
    if (value.empty()) {
        throw CellsException("ListColumn name must be non-empty.");
    }
    _model->SetName(std::string(value));
}

TotalsCalculation ListColumn::GetTotalsCalculation() const noexcept
{
    return TotalsCalculationFromString(_model->GetTotalsRowFunction());
}

void ListColumn::SetTotalsCalculation(TotalsCalculation value)
{
    _model->SetTotalsRowFunction(TotalsCalculationToString(value));
}

std::string ListColumn::GetTotalsRowLabel() const
{
    return _model->GetTotalsRowLabel();
}

void ListColumn::SetTotalsRowLabel(std::string_view value)
{
    _model->SetTotalsRowLabel(std::string(value));
}

std::string ListColumn::GetTotalsRowFormula() const
{
    return _model->GetTotalsRowFormula();
}

void ListColumn::SetTotalsRowFormula(std::string_view value)
{
    _model->SetTotalsRowFormula(std::string(value));
}

}}  // namespace Aspose::Cells_FOSS
