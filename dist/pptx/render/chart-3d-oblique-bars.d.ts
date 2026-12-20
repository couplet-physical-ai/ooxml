/**
 * Bars, gridlines and value-label text for the right-angle-axes 3D bar chart
 * (`chart-3d-oblique-layout.ts`), in the layout's world space.
 *
 * @module chart-3d-oblique-bars
 */
import type { PptxBar3DShape, PptxChartData } from 'ooxml-core/pptx';
import type { ObliqueBar, ObliqueChartLayout, ObliqueGridline, ObliqueTaper } from './chart-3d-oblique-layout.js';
import type { ChartViewModel } from './chart-view-model-types.js';
type Grouping = ObliqueChartLayout['grouping'];
/** Value-axis label text (`percentStacked` axes read as whole percents). */
export declare function formatValueLabel(chartData: PptxChartData, grouping: Grouping, v: number): string;
/**
 * A shaped bar's taper between world positions `lo` and `hi` along a value
 * axis `extent` long. A cone or pyramid comes to a point at its value end
 * (the far end from the baseline, so a negative bar points down); the
 * `...ToMax` shapes are slices of one solid whose apex sits at the axis end.
 */
export declare function obliqueBarTaper(shape: PptxBar3DShape, lo: number, hi: number, extent: number, value: number): ObliqueTaper;
export declare function buildBars(chartData: PptxChartData, vm: ChartViewModel, layout: ObliqueChartLayout, dims: {
    nCat: number;
    slots: number;
    rows: number;
    gapWidth: number;
    gapDepth: number;
}): ObliqueBar[];
export declare function buildGridlines(layout: ObliqueChartLayout): ObliqueGridline[];
export {};
//# sourceMappingURL=chart-3d-oblique-bars.d.ts.map