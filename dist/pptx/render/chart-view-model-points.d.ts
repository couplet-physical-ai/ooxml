/**
 * chart-view-model-points.ts: pie / doughnut, scatter, bubble and radar
 * geometry of the chart engine. Split out of `chart-view-model.ts`, which
 * re-exports everything here.
 *
 * @module chart-view-model-points
 */
import type { PptxChartData, PptxChartSeries } from 'ooxml-core/pptx';
import type { ValueRange } from './chart-view-model-scale.js';
import type { PlotLayout } from './chart-view-model-types.js';
export interface PieSliceGeometry {
    d: string;
    midAngle: number;
    labelX: number;
    labelY: number;
    /** Edge angles (radians) and centre (after any explosion), for `bestFit` labels. */
    startAngle: number;
    endAngle: number;
    cx: number;
    cy: number;
}
export declare function computePieSlicePath(cx: number, cy: number, outerR: number, innerR: number, startAngle: number, endAngle: number): PieSliceGeometry;
/** Constant padding (px) PowerPoint leaves inside an automatic pie plot area. */
export declare const PIE_AUTO_INSET_PX = 6.7;
export declare function computePieLayout(elementWidth: number, elementHeight: number, chartData: PptxChartData, isDoughnut: boolean): {
    cx: number;
    cy: number;
    outerR: number;
    innerR: number;
    size: number;
};
/** Options for {@link computePieSlices}: start-angle rotation and per-slice explosion. */
export interface PieSliceOptions {
    /** Absolute start angle (radians). Defaults to -PI/2 (12 o'clock). */
    startAngle?: number;
    /** Per-slice pull-out distance as a percentage of the outer radius (0-100). */
    explosions?: ReadonlyArray<number>;
}
export declare function computePieSlices(values: ReadonlyArray<number>, cx: number, cy: number, outerR: number, innerR: number, options?: PieSliceOptions): PieSliceGeometry[];
export interface ScatterDot {
    cx: number;
    cy: number;
}
/**
 * X values a scatter / bubble series is plotted against.
 *
 * The series' own `c:xVal` wins. Only when it has none does the chart-level
 * category list stand in, which is all the engine used to have and is why every
 * series in a multi-series scatter was plotted against series 1's x axis.
 *
 * Lives here (not `chart-cartesian-plots.ts`, its original home) so
 * `chart-scatter-x-axis.ts` can share it without a circular import: that
 * module builds the X axis's own nice min/max/major-unit scale, and
 * `chart-cartesian-plots.ts` / `chart-cartesian-bubbles.ts` need that same
 * scale to place their points on it.
 */
export declare function seriesXValues(chartData: PptxChartData, series: PptxChartSeries): ReadonlyArray<number> | undefined;
/**
 * The x extent a scatter / bubble plot is drawn against.
 *
 * Every `CT_ScatterSer` / `CT_BubbleSer` carries its own `c:xVal`, so the
 * domain has to be computed ACROSS series before any of them is projected;
 * letting each series derive its own min/span would stretch every series to
 * fill the plot and destroy the relationship between them.
 */
export interface ScatterXDomain {
    min: number;
    span: number;
}
/**
 * Union x domain of several series' x values. Returns `undefined` when no
 * series declares a finite x value, in which case callers fall back to
 * positioning points by index.
 */
export declare function computeScatterXDomain(perSeriesXValues: ReadonlyArray<ReadonlyArray<number> | undefined>): ScatterXDomain | undefined;
export declare function computeScatterDots(values: ReadonlyArray<number>, maxXIndex: number, layout: PlotLayout, range: ValueRange, xValues?: ReadonlyArray<number>, xDomain?: ScatterXDomain): ScatterDot[];
export { computeBubbleRadius } from 'ooxml-core/chart';
export type { BubbleRadiusOptions } from 'ooxml-core/chart';
export { computeRadarPoints, radarAngle, radarRingPoints } from './chart-radar-geometry.js';
export type { RadarPoint } from './chart-radar-geometry.js';
//# sourceMappingURL=chart-view-model-points.d.ts.map