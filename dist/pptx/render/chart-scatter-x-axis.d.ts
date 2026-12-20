/**
 * chart-scatter-x-axis.ts: a genuine "nice" VALUE axis for a scatter/bubble
 * chart's X axis (Excel-style automatic min/max/major-unit, vertical
 * gridlines), reusing the exact same maths the Y value axis already gets.
 *
 * OOXML gives a scatter/bubble chart TWO `c:valAx` elements (never a
 * `c:catAx`): one `axPos="l"` (the Y axis every cartesian kind already
 * scales), one `axPos="b"` (the X axis). The engine used to treat that X
 * axis as a row of evenly-spaced CATEGORY labels (`chartData.categories`,
 * itself a side effect of the embedded-workbook fallback reading the X
 * column generically), so it drew the raw data values themselves as tick
 * labels with no gridlines at all, instead of PowerPoint's own rounded
 * "0, 0.5, 1, 1.5, ..." scale with a vertical gridline at each tick.
 *
 * Reuses `computeValueRangeForAxis` (the same automatic-scale + `c:min`/
 * `c:max`/`c:majorUnit` honouring the Y axis uses) by feeding it "pseudo
 * series" whose `values` are each real series' X data
 * (`seriesXValues`), so a single well-tested function produces both axes'
 * bounds with no separate min/max algorithm to drift.
 *
 * @module chart-scatter-x-axis
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { PlotLayout, SvgLine, SvgText, ValueRange } from './chart-view-model.js';
export interface ScatterXAxisPlan {
    /**
     * The resolved X-axis range, in real data units (not pixels). `undefined`
     * when not one series carries a finite X value (no `c:xVal` and no numeric
     * `chartData.categories` to fall back to): there is no real X axis to
     * scale, and callers keep their own point-order fallback instead of
     * plotting everything at a meaningless {min:0, max:1}.
     */
    range: ValueRange | undefined;
    gridlines: SvgLine[];
    labels: SvgText[];
    /** Map a real X value to its pixel X inside the plot box. Identity when `range` is `undefined`. */
    toPixelX: (value: number) => number;
}
/**
 * Build the nice-scaled X-axis range, vertical gridlines/tick marks, bottom
 * tick labels, and a value-to-pixel mapper for a scatter or bubble chart.
 */
export declare function buildScatterXAxisPlan(chartData: PptxChartData, layout: PlotLayout): ScatterXAxisPlan;
//# sourceMappingURL=chart-scatter-x-axis.d.ts.map