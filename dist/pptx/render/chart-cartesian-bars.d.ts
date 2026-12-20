/**
 * chart-cartesian-bars.ts: bar / column plot-primitive builders for the enriched
 * cartesian chart engine (clustered, stacked, percentStacked).
 *
 * Split out of `chart-cartesian-plots.ts` to keep each module within the repo's
 * ~300-LOC limit. Pure helpers consumed by `buildCartesianViewModel`. Clustered
 * bars honour a secondary value range; non-percent stacked uses
 * `computeStackedBarRects`; percentStacked normalises each category to 100%
 * with in-bar percent labels (matching React).
 *
 * @module chart-cartesian-bars
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { SeriesPlotResult } from './chart-cartesian-plots.js';
import type { PlotLayout, ValueRange } from './chart-view-model.js';
/**
 * Bar primitives for clustered / stacked / percentStacked, honouring a secondary
 * value range for secondary-mapped series (clustered only). Returns rects + data
 * labels. Mirrors React's `renderDefaultBarChart` / `renderStackedBarChart`.
 */
export declare function buildBars(chartData: PptxChartData, catCount: number, layout: PlotLayout, primaryRange: ValueRange, secondaryRange: ValueRange | undefined, secondaryIdx: ReadonlySet<number>, grouping: 'clustered' | 'stacked' | 'percentStacked', sourceIndices: ReadonlyArray<number>): SeriesPlotResult;
//# sourceMappingURL=chart-cartesian-bars.d.ts.map