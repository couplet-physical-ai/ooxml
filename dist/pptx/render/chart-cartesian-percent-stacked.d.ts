/**
 * chart-cartesian-percent-stacked.ts: the percentStacked bar/column builder,
 * split out of `chart-cartesian-bars.ts` (which still owns clustered and
 * plain stacked) to keep each module within the repo's ~300-LOC limit.
 *
 * @module chart-cartesian-percent-stacked
 */
import type { PptxChartData, PptxChartSeries } from 'ooxml-core/pptx';
import type { SeriesPlotResult } from './chart-cartesian-plots.js';
import type { PlotLayout, ValueRange } from './chart-view-model.js';
/**
 * Build percentStacked bar/column primitives: normalise each category to
 * 100% with in-bar percent labels (matching React's `renderStackedBarChart`).
 * `invertNegativeFill` is injected from `chart-cartesian-bars.ts` (the only
 * other consumer of `c:invertIfNegative`) rather than duplicated here.
 */
export declare function buildPercentStackedBars(chartData: PptxChartData, catCount: number, layout: PlotLayout, primaryRange: ValueRange, sourceIndices: ReadonlyArray<number>, invertNegativeFill: (series: PptxChartSeries, pointIndex: number, value: number, baseFill: string) => string): SeriesPlotResult;
//# sourceMappingURL=chart-cartesian-percent-stacked.d.ts.map