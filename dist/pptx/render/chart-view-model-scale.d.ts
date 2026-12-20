/**
 * chart-view-model-scale.ts: palette, value-range and axis-value helpers of
 * the chart engine. Split out of `chart-view-model.ts`, which re-exports
 * everything here; see that module's header for the palette caveat.
 *
 * @module chart-view-model-scale
 */
import type { PptxChartSeries } from 'ooxml-core/pptx';
import { computeAxisValueRange, computeAxisStackedValueRange } from 'ooxml-core/chart';
/**
 * Default Office accent palette (accent1-accent6 plus the two chart extras).
 *
 * An alias of `DEFAULT_CHART_PALETTE` (chart-helpers.ts), on purpose: the two
 * shared entry points used to carry different fallback palettes, so the same
 * unstyled chart painted Office accents in one binding and a Tailwind-ish set
 * in another depending on which helper its renderer imported.
 */
export declare const DEFAULT_PALETTE: readonly string[];
/** Return the palette colour for an index, preferring a parsed colour palette. */
export declare function paletteColor(index: number, colorPalette: readonly string[] | undefined): string;
/**
 * Resolve a series' colour, preferring the series' own `color` property, then
 * its marker fill (scatter series often author `a:ln/a:noFill` on the series
 * and put the colour on `c:marker/c:spPr`; the points paint that fill, so the
 * legend swatch must match it), then the palette.
 */
export declare function seriesColor(series: PptxChartSeries, index: number, colorPalette: readonly string[] | undefined): string;
/** Min/max/span of a value axis. */
export interface ValueRange {
    min: number;
    max: number;
    span: number;
    /** When true, the range is log-scaled (min/max are data-space power-of-base bounds, span is in log-space). */
    logScale?: boolean;
    /** Logarithmic base (e.g. 10, 2, Math.E). Only meaningful when logScale is true. */
    logBase?: number;
    /** Whether values increase from top to bottom. */
    reverseOrder?: boolean;
    /**
     * Step between major gridlines when the bounds came from the automatic
     * scale. See the same field on `ValueRange` in `chart-helpers.ts`.
     */
    majorUnit?: number;
}
/**
 * Automatic Y-axis range, on PowerPoint's terms. See `chart-axis-nice.ts`; this
 * mirrors `computeValueRange` in `chart-helpers.ts`.
 *
 * @param plotHeightPx The chart's plot-area height (`PlotLayout.plotHeight`),
 *   when the caller has it; see `axisTargetIntervals`'s doc comment for why
 *   this changes the gridline count PowerPoint's automatic scale picks.
 */
export declare const computeValueRange: typeof computeAxisValueRange;
/**
 * Value range for a stacked bar: the per-category sums, then the same automatic
 * scale as any other value axis.
 *
 * @param plotHeightPx See `computeValueRange`'s parameter of the same name.
 */
export declare const computeStackedValueRange: typeof computeAxisStackedValueRange;
/**
 * Map a data value to a Y pixel coordinate (top = max, bottom = min).
 * Routes through logarithmic scaling when `range.logScale` is set (the branch is
 * inlined here, mirroring `valueToYLog` in `chart-axis.ts`, to avoid a circular
 * import). Linear behaviour is unchanged when `logScale`/`logBase` are absent.
 */
export declare function valueToY(val: number, range: ValueRange, topY: number, bottomY: number): number;
/**
 * Format a numeric axis or data label to a short human-readable string, or
 * through the chart's own `c:numFmt/@formatCode` when it declares one. See
 * `formatAxisValue` in `chart-helpers.ts`, which this mirrors.
 */
export declare function formatAxisValue(val: number, formatCode?: string): string;
/**
 * Build the hover-tooltip text for a plain data mark (bar / line / area /
 * scatter / bubble / pie / radar point), projected as each primitive's `title`
 * field (see the doc comment on `SvgPath.title`).
 *
 * Mirrors the region map's own `"<name>: <value>"` tooltip (chart-waterfall-map.ts):
 * join whichever of the series name and category/point label are known, then
 * append the formatted value. Either label may be absent (a scatter/bubble
 * point has no category; an un-named series has no name); the result degrades
 * to just the value when neither is.
 */
export declare function buildMarkTooltip(seriesName: string | undefined, categoryLabel: string | undefined, value: number, numberFormat?: string): string;
//# sourceMappingURL=chart-view-model-scale.d.ts.map