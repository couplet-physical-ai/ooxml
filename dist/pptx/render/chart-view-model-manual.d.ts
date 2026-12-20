/**
 * chart-view-model-manual.ts: the `c:manualLayout` post-pass for the chart
 * title and legend.
 *
 * The plot area's manual layout is honoured where the plot rect is computed
 * (`computePlotLayout`, `computePieLayout`), which every kind's builder goes
 * through. Title and legend anchors, however, are stamped by each builder
 * (cartesian, combo, pie, radar, surface, ...) from its own defaults, so the
 * manual placement is applied once here, after the builder has produced its
 * automatic anchor: that automatic anchor is what a `factor`-mode offset is
 * relative to.
 *
 * @module chart-view-model-manual
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { ChartFrameSize } from './chart-manual-layout.js';
import type { ChartViewModel } from './chart-view-model-types.js';
/**
 * Re-anchor a finished view-model's title and legend from
 * `chartData.layouts`. Returns the view-model unchanged when the chart
 * declares no manual title / legend layout, or the region is not shown.
 *
 * @param frame - The chart element's box; manual layouts are fractions of it.
 */
export declare function withManualLayouts(vm: ChartViewModel, chartData: Pick<PptxChartData, 'layouts'>, frame: ChartFrameSize): ChartViewModel;
//# sourceMappingURL=chart-view-model-manual.d.ts.map