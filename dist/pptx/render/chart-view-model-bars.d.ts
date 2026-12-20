/**
 * chart-view-model-bars.ts: bar / column rectangle and line-point geometry of
 * the chart engine. Split out of `chart-view-model.ts`, which re-exports
 * everything here.
 *
 * @module chart-view-model-bars
 */
import type { PptxChartSeries } from 'ooxml-core/pptx';
import type { ValueRange } from './chart-view-model-scale.js';
import type { PlotLayout } from './chart-view-model-types.js';
export interface BarRect {
    x: number;
    y: number;
    w: number;
    h: number;
    fill: string;
    /** Source series index, carried so plot builders can tag interactive parts. */
    seriesIndex?: number;
    /** Source category index, carried so plot builders can tag interactive parts. */
    pointIndex?: number;
}
export declare function computeBarRects(series: ReadonlyArray<PptxChartSeries>, catCount: number, layout: PlotLayout, range: ValueRange, colorPalette: readonly string[] | undefined): BarRect[];
/**
 * Width of a stacked bar in one category slot. All the series of a stacked
 * chart share one bar, so `c:gapWidth` sizes it the way it sizes a cluster of
 * one. An absent `c:gapWidth` takes the ECMA-376 default of 150%
 * (`DEFAULT_BAR_GAP_WIDTH`), so the bar is 40% of the slot.
 */
export declare function stackedBarWidth(slotWidth: number, gapWidth: number | undefined): number;
/**
 * Clip one stacked segment, running from `base` to `base + value` on the value
 * axis, to the axis range. An explicit `c:min` / `c:max` cuts the segment at
 * the plot edge, as PowerPoint draws it, and a segment wholly outside the
 * range is dropped (`undefined`). Every stacked bar path goes through here.
 */
export declare function clipStackedSegment(base: number, value: number, range: ValueRange): {
    low: number;
    high: number;
} | undefined;
/**
 * Pixel extent of a clipped stacked segment between `baseCoord` (where it
 * sits on the stack) and `tipCoord`. A segment thinner than `minSize` grows
 * away from its base, so it never covers the segment it sits on.
 */
export declare function stackedSegmentExtent(baseCoord: number, tipCoord: number, minSize: number): {
    start: number;
    size: number;
};
/**
 * One rect per non-zero segment of a stacked column chart: each series sits on
 * the running total of the same-sign series below it, and the segment is
 * clipped to the value axis by {@link clipStackedSegment}.
 */
export declare function computeStackedBarRects(series: ReadonlyArray<PptxChartSeries>, catCount: number, layout: PlotLayout, range: ValueRange, colorPalette: readonly string[] | undefined, gapWidth?: number): BarRect[];
export interface LinePoint {
    x: number;
    y: number;
}
export declare function computeLinePoints(values: ReadonlyArray<number>, catCount: number, layout: PlotLayout, range: ValueRange): LinePoint[];
export declare function linePointsToSvgString(points: ReadonlyArray<LinePoint>): string;
//# sourceMappingURL=chart-view-model-bars.d.ts.map