/**
 * chart-cartesian-area.ts: area-chart plot-primitive builder, split out of
 * `chart-cartesian-line-area.ts` (which still owns `buildLines`) to keep each
 * module within the repo's ~300-LOC limit.
 *
 * @module chart-cartesian-area
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { SeriesPlotResult } from './chart-cartesian-plots.js';
import type { LineAreaStacking } from './chart-stacked-series.js';
import type { PlotLayout, ValueRange } from './chart-view-model.js';
/**
 * Build area-chart primitives (fill polygon + outline).
 *
 * Stacked/percentStacked fills the band between this series' running-sum top
 * and the previous series' top (its own base) instead of down to the zero
 * baseline, so layers stack visually like a PowerPoint stacked area chart
 * rather than each series washing over the ones below it. Data labels and
 * marker tooltips read the series' own value (or percent share), matching
 * `buildLines` and stacked bar's label convention.
 */
export declare function buildAreas(chartData: PptxChartData, catCount: number, layout: PlotLayout, range: ValueRange, sourceIndices: ReadonlyArray<number>, xPositions?: ReadonlyArray<number>, stacking?: LineAreaStacking): SeriesPlotResult;
//# sourceMappingURL=chart-cartesian-area.d.ts.map