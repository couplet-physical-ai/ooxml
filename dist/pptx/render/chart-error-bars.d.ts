import type { PptxChartData } from 'ooxml-core/pptx';
import type { PlotLayout, SvgPrimitive, ValueRange } from './chart-view-model.js';
export interface ErrorBarRenderOptions {
    /** Source point indexes in display order after category/date-axis filtering. */
    sourceIndices?: ReadonlyArray<number>;
    /** Exact display X positions for reordered category/date points. */
    xPositions?: ReadonlyArray<number>;
    /** Per-series Y ranges, used by secondary-axis combo series. */
    seriesRanges?: ReadonlyArray<ValueRange | undefined>;
    /** Per-series category mapping mode for mixed bar/line charts. */
    seriesModes?: ReadonlyArray<'line' | 'bar' | undefined>;
    /**
     * A scatter/bubble chart's own nice-scaled X-axis range (see
     * `chart-scatter-x-axis.ts`), shared across every series so an X error bar
     * anchors to the SAME domain the plotted points use. Without it each
     * series fell back to its own tight per-series min/max (`numericXRange`),
     * which drifted from the chart-wide domain the dots share once that
     * domain gained the automatic scale's headroom/rounding.
     */
    scatterXRange?: ValueRange;
}
/** Build X- and Y-direction ChartML error-bar primitives for cartesian series. */
export declare function computeErrorBarPrimitives(chartData: PptxChartData, catCount: number, layout: PlotLayout, range: ValueRange, mode?: 'line' | 'bar', options?: ErrorBarRenderOptions): SvgPrimitive[];
//# sourceMappingURL=chart-error-bars.d.ts.map