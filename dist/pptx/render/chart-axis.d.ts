import type { PptxChartAxisFormatting, PptxChartDataTable, PptxChartSeries } from 'ooxml-core/pptx';
export { computeLogValueRange, computeStackedValueRangeForAxis, computeValueRangeForAxis, computeValueRangeForChart, findLogAxis, generateAxisTicks, generateLogTicks, generateMinorAxisTicks, valueToYLog, } from './chart-axis-range.js';
/** Get the numeric divisor for a built-in display unit name. */
export declare function getDisplayUnitDivisor(unit: string | undefined, customValue?: number): number;
/** Get the human-readable label for a display unit (custom label overrides built-in). */
export declare function getDisplayUnitLabel(unit: string | undefined, customLabel?: string | {
    text?: string;
} | null): string;
/**
 * Format an axis value with display unit scaling applied. PowerPoint writes
 * the scaled value in the axis' General number format, i.e. with as many
 * decimals as it needs (COM-verified charts-com.pptx slide 4: ticks of
 * 1..6 at "thousands" read 0.001 .. 0.006); rounding to one decimal turned
 * every tick of that axis into "0.0".
 */
export declare function formatAxisValueWithUnits(value: number, axis?: PptxChartAxisFormatting): string;
/** Distance left of the plot for a units caption: past the widest tick label. */
export declare function unitsCaptionOffset(tickLabels: ReadonlyArray<{
    text: string;
    fontSize?: number;
}>): number;
/** Options for extended layout computation with secondary axes and data tables. */
export interface LayoutOptions {
    hasSecondaryValueAxis?: boolean;
    hasSecondaryCategoryAxis?: boolean;
    /** The primary (only, in the common case) category axis sits at the top. */
    categoryAxisAtTop?: boolean;
    hasDataTable?: boolean;
    dataTableRowCount?: number;
    /** The primary value-axis labels sit right of the plot (`high`, or `nextTo` with `maxMin`). */
    valueLabelsAtRight?: boolean;
}
/** Check whether any axis in the list is a secondary value axis (position "r"). */
export declare function hasSecondaryValueAxis(axes: PptxChartAxisFormatting[] | undefined): boolean;
/**
 * Check whether the chart has a genuine SECOND category axis positioned at the
 * top (a combo chart with one bottom + one top category axis). A single
 * category axis that itself carries `axPos="t"` (the only axis, just
 * relocated) is NOT a secondary axis: see `isPrimaryCategoryAxisAtTop`.
 */
export declare function hasSecondaryCategoryAxis(axes: PptxChartAxisFormatting[] | undefined): boolean;
/**
 * Check whether the chart's PRIMARY (and, in the common case, only) category
 * axis is positioned at the top of the plot area (`c:catAx/c:axPos val="t"`).
 * Mirrors the axis selection in `chart-category-axis.ts`'s
 * `primaryCategoryAxis`: prefer a non-top axis when one exists (the top one is
 * then the genuine secondary axis, handled separately), otherwise fall back to
 * the first category axis, which is the only one there is.
 */
export declare function isPrimaryCategoryAxisAtTop(axes: PptxChartAxisFormatting[] | undefined): boolean;
/** The primary category axis runs `maxMin` (its first category at the far end). */
export declare function isPrimaryCategoryAxisReversed(axes: PptxChartAxisFormatting[] | undefined): boolean;
/**
 * Whether the primary value axis draws its tick labels at the high end of the category axis
 * (above a bar chart's plot, right of a column chart's), by the shared PowerPoint rule.
 */
export declare function primaryValueLabelsAtCategoryHighEnd(axes: PptxChartAxisFormatting[] | undefined): boolean;
/** Get the secondary value axis formatting, if present. */
export declare function getSecondaryValueAxis(axes: PptxChartAxisFormatting[] | undefined): PptxChartAxisFormatting | undefined;
/** Get the secondary category axis formatting, if present. */
export declare function getSecondaryCategoryAxis(axes: PptxChartAxisFormatting[] | undefined): PptxChartAxisFormatting | undefined;
/** Compute layout options from chart data for use with computeLayout. */
export declare function computeLayoutOptions(axes: PptxChartAxisFormatting[] | undefined, dataTable: PptxChartDataTable | null | undefined, seriesCount: number): LayoutOptions;
/** Get the axis ID of the secondary value axis, if present. */
export declare function getSecondaryValueAxisId(axes: PptxChartAxisFormatting[] | undefined): number | undefined;
/** Get the axis ID of the primary value axis (position "l" or first valAx). */
export declare function getPrimaryValueAxisId(axes: PptxChartAxisFormatting[] | undefined): number | undefined;
/**
 * Determine whether a series is mapped to the secondary axis.
 *
 * A series is secondary if it has an `axisId` that matches the secondary value
 * axis ID. When no axis IDs are set on series this returns false (callers that
 * want a combo heuristic apply it themselves).
 */
export declare function isSeriesOnSecondaryAxis(series: PptxChartSeries, axes: PptxChartAxisFormatting[] | undefined): boolean;
/**
 * Split chart series into primary and secondary groups based on axis mapping.
 *
 * Returns `{ primary, secondary }` where each entry preserves the original index.
 */
export declare function splitSeriesByAxis(series: ReadonlyArray<PptxChartSeries>, axes: PptxChartAxisFormatting[] | undefined): {
    primary: {
        series: PptxChartSeries;
        index: number;
    }[];
    secondary: {
        series: PptxChartSeries;
        index: number;
    }[];
};
/** Height occupied by data table rows. */
export declare function computeDataTableHeight(dataTable: PptxChartDataTable | undefined, seriesCount: number): number;
//# sourceMappingURL=chart-axis.d.ts.map