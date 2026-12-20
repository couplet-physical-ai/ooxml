/**
 * chart-cartesian-bubbles.ts: bubble-chart plot-primitive builder, split out
 * of `chart-cartesian-plots.ts` (which still owns `buildScatter` and the
 * shared XY plumbing this file imports) to keep each module within the
 * repo's ~300-LOC limit.
 *
 * @module chart-cartesian-bubbles
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { SeriesPlotResult } from './chart-cartesian-plots.js';
import type { PlotLayout, ValueRange } from './chart-view-model.js';
/**
 * Build bubble-chart primitives.
 *
 * Every series carries its own `c:xVal`, `c:yVal` AND `c:bubbleSize`, so each
 * one is a complete bubble series. The engine used to read sizes off "the third
 * series", which drew equal-sized dots for the ordinary one-series bubble chart
 * and silently deleted every series past the second from a three-series one.
 *
 * Honours `c:bubbleChart`'s three display options (`chartData.bubbleOptions`):
 * `bubbleScale` (a percent multiplier on the whole size envelope), `sizeRepresents`
 * (`'area'`, ECMA-376's own default: radius scales with the square root of the
 * value so the bubble's AREA tracks it; `'w'`: radius scales linearly with the
 * value), and `showNegativeBubbles` (default false: a negative-size point is not
 * plotted at all, matching PowerPoint, rather than floored to zero).
 */
export declare function buildBubbles(chartData: PptxChartData, layout: PlotLayout, range: ValueRange): SeriesPlotResult;
//# sourceMappingURL=chart-cartesian-bubbles.d.ts.map