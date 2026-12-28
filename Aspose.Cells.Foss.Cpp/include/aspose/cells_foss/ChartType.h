#pragma once

namespace Aspose {
namespace Cells_FOSS {

/// Specifies the chart type.
enum class ChartType {
    // Standard 2D types
    Bar,
    Column,
    Line,
    Area,
    Pie,
    Doughnut,
    Scatter,
    Bubble,
    Radar,
    Stock,
    // 3D types
    Bar3D,
    Column3D,
    Line3D,
    Area3D,
    Pie3D,
    Surface3D,
    SurfaceWireframe3D,
    Contour,
    // Modern chartex types - loaded via raw XML only; Add() is not supported
    Waterfall,
    Treemap,
    Sunburst,
    Histogram,
    BoxAndWhisker,
    Funnel,
    Map,
    Unknown,
};

}}  // namespace Aspose::Cells_FOSS
