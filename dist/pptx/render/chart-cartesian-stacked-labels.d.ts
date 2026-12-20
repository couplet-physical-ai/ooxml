/**
 * chart-cartesian-stacked-labels.ts: the (non-percent) stacked bar/column data
 * labels, split out of `chart-cartesian-bars.ts` to keep that file within the
 * repo's ~300-LOC limit.
 *
 * @module chart-cartesian-stacked-labels
 */
import type { PptxChartData, PptxChartSeries } from 'ooxml-core/pptx';
import type { BarRect, PlotLayout, SvgText } from './chart-view-model.js';
/**
 * Push the stacked column data labels, one per drawn segment. Each label is
 * placed on its own segment's rect, which `computeStackedBarRects` has
 * already clipped to the value axis: a segment that an authored `c:min` /
 * `c:max` cuts away entirely has no rect and so no label, and a partly cut
 * segment is labelled on its visible part (its centre for `ctr`, the
 * default when no `c:dLblPos` is authored). `c:dLblPos` (ctr/inBase/inEnd/outEnd) and a per-point
 * `c:dLbl/c:layout` drag go through the same `resolveBarLabelPlacement`
 * pipeline the clustered path uses. A zero value draws no segment and no
 * label, as on the horizontal stacked bar.
 */
export declare function pushStackedBarLabels(chartData: PptxChartData, series: ReadonlyArray<PptxChartSeries>, sourceIndices: ReadonlyArray<number>, rects: ReadonlyArray<BarRect>, layout: PlotLayout, dataLabels: SvgText[]): void;
//# sourceMappingURL=chart-cartesian-stacked-labels.d.ts.map