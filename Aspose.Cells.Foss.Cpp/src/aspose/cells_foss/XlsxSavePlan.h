#pragma once

#include "aspose/cells_foss/XmlDocument.h"
#include "aspose/cells_foss/core/WorkbookModel.h"

#include <cstddef>
#include <string>
#include <unordered_set>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

/// Represents a planned relationship entry in an OPC .rels file.
struct SaveRelationshipEntry {
    std::string id;
    std::string type;
    std::string target;
    std::string targetMode;
    std::string resolvedPartPath;  // Normalized lowercase archive path without leading '/' for internal targets.
};

/// Represents a planned [Content_Types].xml <Override> entry.
struct SaveContentTypeOverride {
    std::string partName;
    std::string contentType;
};

/// Represents a planned companion file attached to a chart part.
struct PlannedChartCompanion {
    std::size_t companionIndex = 0;
    std::string archivePath;
    std::string relsTarget;
};

/// Represents a planned chart (or ChartEx) part and its companion files.
struct PlannedChartFile {
    int globalChartNumber = 0;
    bool isPreserved = false;
    std::size_t sourceIndex = 0;
    std::string chartPartPath;
    std::string chartRelsPath;
    std::vector<PlannedChartCompanion> companions;
    std::vector<SaveRelationshipEntry> relationships;
};

/// Represents planned parts and relationships for one worksheet.
struct WorksheetSavePlan {
    int sheetNumber = 0;
    std::string workbookRelId;
    std::string partPath;
    std::string relsPath;
    int externalHyperlinkCount = 0;
    int tableFileOffset = 0;
    std::vector<std::string> tableRelIds;
    std::vector<std::string> tablePartPaths;
    int drawingNumber = 0;
    std::string drawingPartPath;
    std::string drawingRelsPath;
    std::string drawingRelId;
    int pictureFileOffset = 0;
    int chartFileOffset = 0;
    std::vector<std::string> mediaPartPaths;
    std::vector<SaveRelationshipEntry> drawingRelationships;
    std::vector<PlannedChartFile> charts;
    int commentFileNumber = 0;
    std::string commentsPartPath;
    std::string commentsRelId;
    std::string vmlDrawingPartPath;
    std::string vmlDrawingRelId;
    std::vector<SaveRelationshipEntry> relationships;
};

/// Centralized package part, content-type, and relationship planner for XLSX save.
struct WorkbookSavePlan {
    bool hasCoreProperties = false;
    bool hasExtendedProperties = false;
    bool hasSharedStrings = false;
    bool hasStyles = true;
    bool hasTheme = false;
    bool hasVmlDrawings = false;

    std::vector<SaveRelationshipEntry> rootRelationships;
    std::vector<SaveRelationshipEntry> workbookRelationships;
    std::vector<WorksheetSavePlan> worksheets;

    std::string sharedStringsRelId;
    std::string stylesRelId;
    std::string themeRelId;
    int externalLinkBaseRId = 0;
    std::vector<std::string> externalLinkRelIds;

    std::vector<std::string> imageExtensions;
    std::vector<SaveContentTypeOverride> contentTypeOverrides;
    std::vector<std::string> plannedPartPaths;
    std::unordered_set<std::string> plannedPartPathSet;

    /// Builds a deterministic SavePlan for the given workbook model.
    static WorkbookSavePlan Build(
        const Core::WorkbookModel& model,
        bool hasSharedStrings,
        bool hasCoreProperties,
        bool hasExtendedProperties);

    /// Validates that no duplicate part paths, no duplicate rIds, and no dangling
    /// internal relationship targets exist. Throws WorkbookSaveException on failure.
    void Validate() const;

    /// Builds [Content_Types].xml directly from the planned defaults and overrides.
    XmlDocument BuildContentTypesDocument() const;

    /// Builds _rels/.rels directly from rootRelationships.
    XmlDocument BuildRootRelationshipsDocument() const;

    /// Builds xl/_rels/workbook.xml.rels directly from workbookRelationships.
    XmlDocument BuildWorkbookRelationshipsDocument() const;

    /// Builds xl/worksheets/_rels/sheetN.xml.rels for sheetIndex, or null XmlDocument if empty.
    XmlDocument BuildWorksheetRelationshipsDocument(std::size_t sheetIndex) const;

    /// Builds xl/drawings/_rels/drawingD.xml.rels for sheetIndex, or null XmlDocument if empty.
    XmlDocument BuildDrawingRelationshipsDocument(std::size_t sheetIndex) const;

    /// Builds xl/charts/_rels/chartN.xml.rels for a planned chart, or null XmlDocument if empty.
    XmlDocument BuildChartRelationshipsDocument(std::size_t sheetIndex, std::size_t chartIndex) const;
};

}}  // namespace Aspose::Cells_FOSS
