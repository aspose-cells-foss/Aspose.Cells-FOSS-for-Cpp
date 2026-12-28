#pragma once

#include <memory>
#include <string>
#include <utility>
#include <vector>

#include "aspose/cells_foss/core/DefinedNameModel.h"
#include "aspose/cells_foss/core/DiagnosticBag.h"
#include "aspose/cells_foss/core/DocumentPropertiesModel.h"
#include "aspose/cells_foss/core/ExternalLinkModel.h"
#include "aspose/cells_foss/core/SharedStringRepository.h"
#include "aspose/cells_foss/core/StyleRepository.h"
#include "aspose/cells_foss/core/StyleValue.h"
#include "aspose/cells_foss/core/WorkbookPropertiesModel.h"
#include "aspose/cells_foss/core/WorkbookSettingsModel.h"
#include "aspose/cells_foss/core/WorksheetModel.h"

// NOTE: std::vector<std::shared_ptr<WorksheetModel>> is used so that
// Add and RemoveAt never invalidate references or pointers to surviving
// WorksheetModel instances held by Worksheet facades and Cell handles.

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

/// <summary>
/// Represents workbook model.
/// </summary>
class WorkbookModel final {
public:
    /// <summary>
    /// Initializes a new instance of the WorkbookModel class.
    /// </summary>
    WorkbookModel();

    /// <summary>
    /// Gets the worksheets.
    /// </summary>
    const std::vector<std::shared_ptr<WorksheetModel>>& GetWorksheets() const noexcept { return _worksheets; }
    std::vector<std::shared_ptr<WorksheetModel>>& GetWorksheets() noexcept { return _worksheets; }

    /// <summary>
    /// Gets the settings.
    /// </summary>
    const WorkbookSettingsModel& GetSettings() const noexcept { return _settings; }
    WorkbookSettingsModel& GetSettings() noexcept { return _settings; }

    /// <summary>
    /// Gets the properties.
    /// </summary>
    const WorkbookPropertiesModel& GetProperties() const noexcept { return _properties; }
    WorkbookPropertiesModel& GetProperties() noexcept { return _properties; }

    /// <summary>
    /// Gets the document properties.
    /// </summary>
    const DocumentPropertiesModel& GetDocumentProperties() const noexcept { return _documentProperties; }
    DocumentPropertiesModel& GetDocumentProperties() noexcept { return _documentProperties; }

    /// <summary>
    /// Gets the diagnostics.
    /// </summary>
    const DiagnosticBag& GetDiagnostics() const noexcept { return _diagnostics; }
    DiagnosticBag& GetDiagnostics() noexcept { return _diagnostics; }

    /// <summary>
    /// Gets the styles.
    /// </summary>
    const StyleRepository& GetStyles() const noexcept { return _styles; }
    StyleRepository& GetStyles() noexcept { return _styles; }

    /// <summary>
    /// Gets or sets the shared strings.
    /// </summary>
    const SharedStringRepository& GetSharedStrings() const noexcept { return _sharedStrings; }
    SharedStringRepository& GetSharedStrings() noexcept { return _sharedStrings; }

    /// <summary>
    /// Gets or sets the default style.
    /// </summary>
    const StyleValue& GetDefaultStyle() const noexcept { return _defaultStyle; }
    void SetDefaultStyle(StyleValue value) { _defaultStyle = std::move(value); }

    /// <summary>
    /// Gets or sets the active sheet index.
    /// </summary>
    int GetActiveSheetIndex() const noexcept { return _activeSheetIndex; }
    void SetActiveSheetIndex(int value) noexcept { _activeSheetIndex = value; }

    /// <summary>
    /// Gets the defined names.
    /// </summary>
    const std::vector<DefinedNameModel>& GetDefinedNames() const noexcept { return _definedNames; }
    std::vector<DefinedNameModel>& GetDefinedNames() noexcept { return _definedNames; }

    /// <summary>
    /// Gets or sets the raw XML content of xl/theme/theme1.xml, preserved verbatim on round-trip.
    /// Empty if the workbook has no theme part.
    /// </summary>
    const std::string& GetRawThemeXml() const noexcept { return _rawThemeXml; }
    void SetRawThemeXml(std::string value) { _rawThemeXml = std::move(value); }

    /// <summary>
    /// Gets the list of external link parts, preserved verbatim on round-trip.
    /// Order matches the order of externalReference elements in workbook.xml.
    /// </summary>
    const std::vector<ExternalLinkModel>& GetExternalLinks() const noexcept { return _externalLinks; }
    std::vector<ExternalLinkModel>& GetExternalLinks() noexcept { return _externalLinks; }

private:
    std::vector<std::shared_ptr<WorksheetModel>> _worksheets;
    WorkbookSettingsModel _settings;
    WorkbookPropertiesModel _properties;
    DocumentPropertiesModel _documentProperties;
    DiagnosticBag _diagnostics;
    StyleRepository _styles;
    SharedStringRepository _sharedStrings;
    StyleValue _defaultStyle;
    int _activeSheetIndex = 0;
    std::vector<DefinedNameModel> _definedNames;
    std::string _rawThemeXml;
    std::vector<ExternalLinkModel> _externalLinks;
};

}}}  // namespace Aspose::Cells_FOSS::Core
