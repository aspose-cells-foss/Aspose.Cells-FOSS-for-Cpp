#pragma once

#include <string>
#include <utility>

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

/// Represents the internal model for a single column in an Excel table.
class ListColumnModel final {
public:
    ListColumnModel(int id, std::string name)
        : _id(id)
        , _name(std::move(name))
        , _totalsRowFunction("none")
    {
    }

    int GetId() const noexcept { return _id; }

    const std::string& GetName() const noexcept { return _name; }
    void SetName(std::string value) { _name = std::move(value); }

    const std::string& GetTotalsRowFunction() const noexcept { return _totalsRowFunction; }
    void SetTotalsRowFunction(std::string value) { _totalsRowFunction = std::move(value); }

    const std::string& GetTotalsRowLabel() const noexcept { return _totalsRowLabel; }
    void SetTotalsRowLabel(std::string value) { _totalsRowLabel = std::move(value); }

    const std::string& GetTotalsRowFormula() const noexcept { return _totalsRowFormula; }
    void SetTotalsRowFormula(std::string value) { _totalsRowFormula = std::move(value); }

    const std::string& GetCalculatedColumnFormula() const noexcept { return _calculatedColumnFormula; }
    void SetCalculatedColumnFormula(std::string value) { _calculatedColumnFormula = std::move(value); }

private:
    int _id = 1;
    std::string _name;
    std::string _totalsRowFunction;
    std::string _totalsRowLabel;
    std::string _totalsRowFormula;
    std::string _calculatedColumnFormula;
};

}}}  // namespace Aspose::Cells_FOSS::Core
