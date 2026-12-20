import type { PptxChartData, PptxChartSeries, PptxChartStyle, PptxChartAxisFormatting } from 'ooxml-core/pptx';
import { computeAxisValueRange } from 'ooxml-core/chart';
import { formatCompactAxisValue } from 'ooxml-core/chart';
/**
 * Framework-agnostic chart helpers, a focused Vue port of the React package's
 * `viewer/utils/chart-helpers.ts`, `chart-layout.ts`, and
 * `chart-style-palettes.ts`.
 *
 * This module only covers the common-type renderers (bar / column / stacked /
 * line / area / pie / doughnut) and the shared chrome. Advanced axis/overlay
 * features (log axes, secondary axes, display units, trendlines, error bars,
 * data tables) live in `chart-axis.ts` / `chart-axis-render.ts` /
 * `chart-cartesian.ts` and are consumed via `chart/ChartViewModelSvg.vue`.
 *
 * These small pure helpers are an extraction candidate: long-term they (and
 * their React counterparts) should live in a shared, framework-agnostic
 * package so all three UI bindings reuse one implementation.
 */
export { DEFAULT_CHART_PALETTE, getChartStylePalette } from './chart-style-palette.js';
/**
 * Resolve a series colour: explicit colour → marker fill → parsed palette →
 * style palette. The marker fallback covers scatter series authored with
 * `c:ser/c:spPr/a:ln/a:noFill` plus a coloured `c:marker/c:spPr`: the points
 * paint the marker fill directly, so the legend swatch must match it rather
 * than fall back to the palette.
 */
export declare function seriesColor(series: PptxChartSeries, index: number, styleId?: number, colorPalette?: string[]): string;
/** Palette colour for an index with no series object (e.g. per-slice pie colouring). */
export declare function paletteColor(index: number, styleId?: number, colorPalette?: string[]): string;
export interface ValueRange {
    min: number;
    max: number;
    span: number;
    /** When true, the range represents log-scaled values (see `chart-axis.ts`). */
    logScale?: boolean;
    /** Logarithmic base (e.g. 10, 2, Math.E). Only meaningful when logScale is true. */
    logBase?: number;
    /** Whether values increase from top to bottom (`c:orientation="maxMin"`). */
    reverseOrder?: boolean;
    /**
     * Step between major gridlines when the bounds came from the automatic
     * scale, which always spans a whole number of them. Tick generators use it
     * instead of dividing the span evenly, which is what keeps the labels on
     * round numbers. Absent when an explicit `c:min`/`c:max` overrode the
     * automatic bounds, since the unit no longer divides them.
     */
    majorUnit?: number;
}
/**
 * Automatic Y-axis range, on PowerPoint's terms: zero-anchored where that reads
 * sensibly, padded, and rounded out to whole major units. See
 * `chart-axis-nice.ts` for the rules. Running the axis to the raw data maximum
 * instead put the top gridline on whatever the tallest bar happened to be.
 *
 * @param plotHeightPx The chart's plot-area height (same "px" unit
 *   `computePlotLayout` returns), when the caller has it. PowerPoint's real
 *   gridline count depends on how much vertical room the axis has to label
 *   them in; omitting this falls back to a constant tuned for a short chart
 *   (see `axisTargetIntervals`'s doc comment).
 */
export declare const computeValueRange: typeof computeAxisValueRange;
/**
 * Map a data value to a Y pixel coordinate (top = max, bottom = min).
 * Routes through logarithmic scaling when `range.logScale` is set (the log
 * helpers live in `chart-axis.ts`; the branch is inlined here to avoid a
 * circular import).
 */
export declare function valueToY(val: number, range: ValueRange, topY: number, bottomY: number): number;
/** Compact axis-value formatting; the implementation is `formatCompactAxisValue` in `ooxml-core/chart`. */
export declare const formatAxisValue: typeof formatCompactAxisValue;
export interface PlotLayout {
    plotLeft: number;
    plotTop: number;
    plotRight: number;
    plotBottom: number;
    plotWidth: number;
    plotHeight: number;
    svgWidth: number;
    svgHeight: number;
}
/**
 * Reserved-space options for `computeLayout` (secondary axes + data table).
 * Structurally identical to `LayoutOptions` in `chart-axis.ts`; declared here
 * as a plain shape to avoid a circular import (chart-axis depends on this file).
 */
export interface ComputeLayoutOptions {
    hasSecondaryValueAxis?: boolean;
    hasSecondaryCategoryAxis?: boolean;
    hasDataTable?: boolean;
    dataTableRowCount?: number;
}
/**
 * Compute the plot rectangle within the SVG, reserving room for axes, title,
 * legend, optional secondary axes, and an optional data table.
 */
export declare function computeLayout(elementWidth: number, elementHeight: number, style: PptxChartStyle | undefined, hasAxes: boolean, legendPos: string, options?: ComputeLayoutOptions): PlotLayout;
/** Find the primary value-axis formatting (non-right, or first valAx). */
export declare function getPrimaryValueAxis(axes: PptxChartAxisFormatting[] | undefined): PptxChartAxisFormatting | undefined;
/**
 * Resolve category labels for a chart: use the declared categories, otherwise
 * synthesise 1-based labels for the longest series.
 */
export declare function resolveCategoryLabels(chartData: PptxChartData): string[];
//# sourceMappingURL=chart-helpers.d.ts.map