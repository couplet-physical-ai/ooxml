/**
 * chart-cartesian-plots.ts: per-kind plot-primitive builders for the enriched
 * cartesian chart engine (scatter / bubble). Line and area live in
 * `chart-cartesian-line-area.ts`, bar in `chart-cartesian-bars.ts`.
 *
 * Split out of `chart-cartesian.ts` to keep each module within the repo's
 * ~300-LOC limit. These are pure helpers consumed by `buildCartesianViewModel`;
 * they reuse the geometry primitives in `chart-view-model.ts`.
 *
 * @module chart-cartesian-plots
 */
import type { PptxChartData, PptxChartSeries } from 'ooxml-core/pptx';
import type { ChartPartRef, PlotLayout, SvgPrimitive, SvgText, ValueRange } from './chart-view-model.js';
/**
 * Chart-element pixel box a manual `c:dLbl/c:layout` drag is measured
 * against. Exported for `chart-cartesian-bubbles.ts`, which shares this
 * module's XY plumbing.
 */
export declare function elementFrame(layout: PlotLayout): {
    width: number;
    height: number;
};
/** Aggregate result of a per-kind plot builder: primitives + data labels. */
export interface SeriesPlotResult {
    primitives: SvgPrimitive[];
    dataLabels: SvgText[];
}
/**
 * Hover-tooltip text for an XY (scatter/bubble) point: `"<series>: (x, y)"`.
 * Neither kind has a category label to hang the tooltip off, unlike
 * `buildMarkTooltip`'s bar/line/area/pie/radar marks, so this formats the raw
 * coordinate pair instead. Exported for `chart-cartesian-bubbles.ts`.
 */
export declare function xyMarkTooltip(seriesName: string, xVal: number | undefined, yVal: number, numberFormat: string | undefined): string;
/**
 * Build the marker for a data point (honouring `marker.symbol`/`size`) and push
 * it, unless the symbol is `none`. Shared by the line / area / scatter builders.
 *
 * `pointIndex` is the SOURCE index (the `c:idx` a `c:dPt` is keyed by), not the
 * display position, because a chart with hidden/filtered categories renders
 * fewer points than the series declares and the override must still land on the
 * point the author picked.
 */
export declare function pushMarker(out: SvgPrimitive[], series: PptxChartSeries, pointIndex: number, cx: number, cy: number, fill: string, defaultRadius: number, part: ChartPartRef, opacity?: number, title?: string, seriesPosition?: number): void;
/** Build scatter-chart primitives, honouring `c:scatterStyle` connecting lines. */
export declare function buildScatter(chartData: PptxChartData, layout: PlotLayout, range: ValueRange): SeriesPlotResult;
//# sourceMappingURL=chart-cartesian-plots.d.ts.map