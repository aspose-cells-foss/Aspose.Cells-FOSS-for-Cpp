#pragma once

#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

#include "aspose/cells_foss/core/AutoFilterModel.h"
#include "aspose/cells_foss/core/CellAddress.h"
#include "aspose/cells_foss/core/CellRecord.h"
#include "aspose/cells_foss/core/ChartModel.h"
#include "aspose/cells_foss/core/ColorValue.h"
#include "aspose/cells_foss/core/ColumnRangeModel.h"
#include "aspose/cells_foss/core/CommentModel.h"
#include "aspose/cells_foss/core/ConditionalFormattingModel.h"
#include "aspose/cells_foss/core/DrawingRelationshipModel.h"
#include "aspose/cells_foss/core/HyperlinkModel.h"
#include "aspose/cells_foss/core/ListObjectModel.h"
#include "aspose/cells_foss/core/MergeRegion.h"
#include "aspose/cells_foss/core/PageSetupModel.h"
#include "aspose/cells_foss/core/PictureModel.h"
#include "aspose/cells_foss/core/RowModel.h"
#include "aspose/cells_foss/core/ShapeImageModel.h"
#include "aspose/cells_foss/core/ShapeModel.h"
#include "aspose/cells_foss/core/SheetVisibility.h"
#include "aspose/cells_foss/core/ValidationModel.h"
#include "aspose/cells_foss/core/WorksheetProtectionModel.h"
#include "aspose/cells_foss/core/WorksheetViewModel.h"

namespace Aspose {
namespace Cells_FOSS {
namespace Core {

/// <summary>
/// Represents worksheet model.
/// </summary>
class WorksheetModel final {
public:
    /// <summary>
    /// Initializes a new instance of the WorksheetModel class.
    /// </summary>
    /// <param name="name">The name.</param>
    explicit WorksheetModel(std::string_view name);

    /// <summary>
    /// Gets or sets the name.
    /// </summary>
    const std::string& GetName() const noexcept { return _name; }
    void SetName(std::string value) { _name = std::move(value); }

    /// <summary>
    /// Gets or sets the visibility.
    /// </summary>
    SheetVisibility GetVisibility() const noexcept { return _visibility; }
    void SetVisibility(SheetVisibility value) noexcept { _visibility = value; }

    /// <summary>
    /// Gets the cells.
    /// </summary>
    const std::unordered_map<CellAddress, CellRecord>& GetCells() const noexcept { return _cells; }
    std::unordered_map<CellAddress, CellRecord>& GetCells() noexcept { return _cells; }

    /// <summary>
    /// Gets the rows.
    /// </summary>
    const std::unordered_map<int, RowModel>& GetRows() const noexcept { return _rows; }
    std::unordered_map<int, RowModel>& GetRows() noexcept { return _rows; }

    /// <summary>
    /// Gets the columns.
    /// </summary>
    const std::vector<ColumnRangeModel>& GetColumns() const noexcept { return _columns; }
    std::vector<ColumnRangeModel>& GetColumns() noexcept { return _columns; }

    /// <summary>
    /// Gets the merge regions.
    /// </summary>
    const std::vector<MergeRegion>& GetMergeRegions() const noexcept { return _mergeRegions; }
    std::vector<MergeRegion>& GetMergeRegions() noexcept { return _mergeRegions; }

    /// <summary>
    /// Gets the hyperlinks.
    /// </summary>
    const std::vector<std::shared_ptr<HyperlinkModel>>& GetHyperlinks() const noexcept { return _hyperlinks; }
    std::vector<std::shared_ptr<HyperlinkModel>>& GetHyperlinks() noexcept { return _hyperlinks; }

    /// <summary>
    /// Gets the validations.
    /// </summary>
    const std::vector<std::shared_ptr<ValidationModel>>& GetValidations() const noexcept { return _validations; }
    std::vector<std::shared_ptr<ValidationModel>>& GetValidations() noexcept { return _validations; }

    /// <summary>
    /// Gets the conditional formattings.
    /// </summary>
    const std::vector<std::shared_ptr<ConditionalFormattingModel>>& GetConditionalFormattings() const noexcept { return _conditionalFormattings; }
    std::vector<std::shared_ptr<ConditionalFormattingModel>>& GetConditionalFormattings() noexcept { return _conditionalFormattings; }

    /// <summary>
    /// Gets the Excel tables (ListObjects).
    /// </summary>
    const std::vector<std::shared_ptr<ListObjectModel>>& GetListObjects() const noexcept { return _listObjects; }
    std::vector<std::shared_ptr<ListObjectModel>>& GetListObjects() noexcept { return _listObjects; }

    /// <summary>
    /// Gets the worksheet comments.
    /// </summary>
    const std::vector<std::shared_ptr<CommentModel>>& GetComments() const noexcept { return _comments; }
    std::vector<std::shared_ptr<CommentModel>>& GetComments() noexcept { return _comments; }

    /// <summary>
    /// Gets the worksheet pictures.
    /// </summary>
    const std::vector<std::shared_ptr<PictureModel>>& GetPictures() const noexcept { return _pictures; }
    std::vector<std::shared_ptr<PictureModel>>& GetPictures() noexcept { return _pictures; }

    /// <summary>
    /// Gets the worksheet shapes.
    /// </summary>
    const std::vector<std::shared_ptr<ShapeModel>>& GetShapes() const noexcept { return _shapes; }
    std::vector<std::shared_ptr<ShapeModel>>& GetShapes() noexcept { return _shapes; }

    /// <summary>
    /// Gets images embedded inside shape/group-shape raw XML.
    /// </summary>
    const std::vector<std::shared_ptr<ShapeImageModel>>& GetShapeImages() const noexcept { return _shapeImages; }
    std::vector<std::shared_ptr<ShapeImageModel>>& GetShapeImages() noexcept { return _shapeImages; }

    /// <summary>
    /// Gets the worksheet charts.
    /// </summary>
    const std::vector<std::shared_ptr<ChartModel>>& GetCharts() const noexcept { return _charts; }
    std::vector<std::shared_ptr<ChartModel>>& GetCharts() noexcept { return _charts; }

    /// <summary>
    /// Gets charts referenced inside preserved raw shape XML.
    /// </summary>
    const std::vector<std::shared_ptr<ChartModel>>& GetPreservedCharts() const noexcept { return _preservedCharts; }
    std::vector<std::shared_ptr<ChartModel>>& GetPreservedCharts() noexcept { return _preservedCharts; }

    /// <summary>
    /// Gets preserved drawing relationships referenced by raw shape XML.
    /// </summary>
    const std::vector<std::shared_ptr<DrawingRelationshipModel>>& GetPreservedDrawingRelationships() const noexcept { return _preservedDrawingRelationships; }
    std::vector<std::shared_ptr<DrawingRelationshipModel>>& GetPreservedDrawingRelationships() noexcept { return _preservedDrawingRelationships; }

    /// <summary>
    /// Gets or sets the preserved VML root &lt;xml ...&gt; start tag (with extra xmlns declarations if any).
    /// </summary>
    const std::string& GetRawVmlRootStartTag() const noexcept { return _rawVmlRootStartTag; }
    void SetRawVmlRootStartTag(std::string value) { _rawVmlRootStartTag = std::move(value); }

    /// <summary>
    /// Gets the page setup.
    /// </summary>
    const PageSetupModel& GetPageSetup() const noexcept { return _pageSetup; }
    PageSetupModel& GetPageSetup() noexcept { return _pageSetup; }

    /// <summary>
    /// Gets the view.
    /// </summary>
    const WorksheetViewModel& GetView() const noexcept { return _view; }
    WorksheetViewModel& GetView() noexcept { return _view; }

    /// <summary>
    /// Gets the protection.
    /// </summary>
    const WorksheetProtectionModel& GetProtection() const noexcept { return _protection; }
    WorksheetProtectionModel& GetProtection() noexcept { return _protection; }

    /// <summary>
    /// Gets the auto filter.
    /// </summary>
    const AutoFilterModel& GetAutoFilter() const noexcept { return _autoFilter; }
    AutoFilterModel& GetAutoFilter() noexcept { return _autoFilter; }

    /// <summary>
    /// Gets or sets the tab color.
    /// </summary>
    const std::optional<ColorValue>& GetTabColor() const noexcept { return _tabColor; }
    void SetTabColor(std::optional<ColorValue> value) noexcept { _tabColor = value; }

    /// <summary>
    /// Gets or sets sheetFormatPr@baseColWidth.
    /// </summary>
    std::optional<int> GetBaseColumnWidth() const noexcept { return _baseColumnWidth; }
    void SetBaseColumnWidth(std::optional<int> value) noexcept { _baseColumnWidth = value; }

    /// <summary>
    /// Gets or sets sheetFormatPr@defaultColWidth.
    /// </summary>
    std::optional<double> GetDefaultColumnWidth() const noexcept { return _defaultColumnWidth; }
    void SetDefaultColumnWidth(std::optional<double> value) noexcept { _defaultColumnWidth = value; }

    /// <summary>
    /// Gets or sets sheetFormatPr@defaultRowHeight (in points).
    /// </summary>
    std::optional<double> GetDefaultRowHeight() const noexcept { return _defaultRowHeight; }
    void SetDefaultRowHeight(std::optional<double> value) noexcept { _defaultRowHeight = value; }

    /// <summary>
    /// Gets or sets sheetFormatPr@customHeight.
    /// </summary>
    std::optional<bool> GetCustomHeight() const noexcept { return _customHeight; }
    void SetCustomHeight(std::optional<bool> value) noexcept { _customHeight = value; }

private:
    std::string _name;
    SheetVisibility _visibility = SheetVisibility::Visible;
    std::unordered_map<CellAddress, CellRecord> _cells;
    std::unordered_map<int, RowModel> _rows;
    std::vector<ColumnRangeModel> _columns;
    std::vector<MergeRegion> _mergeRegions;
    std::vector<std::shared_ptr<HyperlinkModel>> _hyperlinks;
    std::vector<std::shared_ptr<ValidationModel>> _validations;
    std::vector<std::shared_ptr<ConditionalFormattingModel>> _conditionalFormattings;
    std::vector<std::shared_ptr<ListObjectModel>> _listObjects;
    std::vector<std::shared_ptr<CommentModel>> _comments;
    std::vector<std::shared_ptr<PictureModel>> _pictures;
    std::vector<std::shared_ptr<ShapeModel>> _shapes;
    std::vector<std::shared_ptr<ShapeImageModel>> _shapeImages;
    std::vector<std::shared_ptr<ChartModel>> _charts;
    std::vector<std::shared_ptr<ChartModel>> _preservedCharts;
    std::vector<std::shared_ptr<DrawingRelationshipModel>> _preservedDrawingRelationships;
    std::string _rawVmlRootStartTag;
    PageSetupModel _pageSetup;
    WorksheetViewModel _view;
    WorksheetProtectionModel _protection;
    AutoFilterModel _autoFilter;
    std::optional<ColorValue> _tabColor;
    std::optional<int> _baseColumnWidth;
    std::optional<double> _defaultColumnWidth;
    std::optional<double> _defaultRowHeight;
    std::optional<bool> _customHeight;
};

}}}  // namespace Aspose::Cells_FOSS::Core
