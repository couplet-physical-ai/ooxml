/**
 * chart-horizontal-bars.ts: transposed (horizontal) bar-chart view-model
 * builder for `c:barDir val="bar"` charts.
 *
 * The cartesian engine in `chart-cartesian.ts` is column-oriented: categories
 * run along the x axis and values up the y axis. A PowerPoint "Bar" chart is
 * the transpose (categories down the left, values along the bottom), so this
 * module builds that layout directly: vertical value gridlines, bottom value
 * labels, left-anchored category labels, and bars growing from the zero line
 * to the right. Clustered, stacked and percentStacked groupings are covered;
 * secondary-axis series, trendlines and data tables fall outside this builder
 * (charts using those keep the column engine's vertical rendering).
 *
 * @module chart-horizontal-bars
 */
import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ChartViewModel } from './chart-view-model.js';
export { valueToX } from './chart-horizontal-bars-helpers.js';
/**
 * Build the full horizontal-bar view-model. Mirrors the column engine's
 * clustered / stacked / percentStacked geometry with the axes transposed.
 */
export declare function buildHorizontalBarViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>): ChartViewModel;
//# sourceMappingURL=chart-horizontal-bars.d.ts.map