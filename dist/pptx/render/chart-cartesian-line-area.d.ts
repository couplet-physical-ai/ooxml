/**
 * chart-cartesian-line-area.ts: line and area plot-primitive builders for the
 * enriched cartesian chart engine, including stacked / percentStacked
 * geometry.
 *
 * Split out of `chart-cartesian-plots.ts` to keep each module within the
 * repo's ~300-LOC limit. Pure helpers consumed by `buildCartesianViewModel`;
 * they reuse the geometry primitives in `chart-view-model.ts`, the running-sum
 * math in `chart-stacked-series.ts`, and `pushMarker` from
 * `chart-cartesian-plots.ts` (shared with scatter).
 *
 * @module chart-cartesian-line-area
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { SeriesPlotResult } from './chart-cartesian-plots.js';
import type { LineAreaStacking } from './chart-stacked-series.js';
import type { PlotLayout, ValueRange } from './chart-view-model.js';
/**
 * Build line-chart primitives, honouring a secondary value range per series
 * (clustered only: `stacking !== 'clustered'` always plots against
 * `primaryRange`, matching `isStacked` disabling the secondary-axis split in
 * chart-cartesian.ts).
 *
 * Stacked/percentStacked plots each series at its running-sum height (each
 * line sits on top of the ones below it, so the top-most line traces the
 * category total), computed from every series' own blank-resolved values via
 * `computeStackedSeriesPlots`. Data labels and marker tooltips still read the
 * series' own value (or percent share), not the cumulative height it is
 * plotted at, mirroring stacked bar's label convention.
 */
export declare function buildLines(chartData: PptxChartData, catCount: number, layout: PlotLayout, primaryRange: ValueRange, secondaryRange: ValueRange | undefined, secondaryIdx: ReadonlySet<number>, sourceIndices: ReadonlyArray<number>, xPositions?: ReadonlyArray<number>, stacking?: LineAreaStacking): SeriesPlotResult;
//# sourceMappingURL=chart-cartesian-line-area.d.ts.map