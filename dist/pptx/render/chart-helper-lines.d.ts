/**
 * chart-helper-lines.ts: shared drop-line / hi-low-line / up-down-bar primitives.
 *
 * OOXML line and stock charts may declare `c:dropLines`, `c:hiLowLines`, and
 * `c:upDownBars` on the chart-type container. Historically these rendered only
 * in the React chart chrome (drop/hi-low), and up-down bars nowhere, so the
 * framework-agnostic view-model (Vue / Angular / Vanilla / Svelte) never drew
 * them. These pure builders project each into `SvgPrimitive[]` so every binding
 * renders them from a single source.
 *
 *   dropLines   - a vertical line from each data point down to the axis baseline.
 *   hiLowLines  - a vertical line spanning the highest and lowest series value
 *                 in each category (requires >= 2 series).
 *   upDownBars  - a bar between the first and last series value in each category,
 *                 coloured by whether the last value rose or fell (>= 2 series).
 *
 * @module chart-helper-lines
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { PlotLayout, SvgLine, SvgRect, ValueRange } from './chart-view-model.js';
/** Placement context shared by the helper-line builders. */
export interface HelperLineOptions {
    /** `'bar'` centres on category slots; `'line'` anchors at data points. */
    mode: 'line' | 'bar';
    /** Pre-computed per-category X positions (from the horizontal-axis builder). */
    xPositions?: ReadonlyArray<number>;
}
/**
 * Drop lines: a vertical line from every data point down to the value-axis
 * baseline (`range.min`). Returns `[]` when `c:dropLines` is absent.
 */
export declare function computeDropLinePrimitives(chartData: PptxChartData, layout: PlotLayout, range: ValueRange, catCount: number, options: HelperLineOptions): SvgLine[];
/**
 * Hi-low lines: a vertical line joining the highest and lowest series value in
 * each category. Returns `[]` when `c:hiLowLines` is absent or fewer than two
 * series are present.
 */
export declare function computeHiLowLinePrimitives(chartData: PptxChartData, layout: PlotLayout, range: ValueRange, catCount: number, options: HelperLineOptions): SvgLine[];
/**
 * Up-down bars: a bar between the first and last series value in each category.
 * Rising categories (last >= first) use the `upBars` fill, falling ones the
 * `downBars` fill. Returns `[]` when `c:upDownBars` is absent or fewer than two
 * series are present.
 */
export declare function computeUpDownBarPrimitives(chartData: PptxChartData, layout: PlotLayout, range: ValueRange, catCount: number, options: HelperLineOptions): SvgRect[];
/**
 * Convenience: all three helper-line families for a chart, concatenated.
 * Drawn under the series marks by the caller (they push the data marks first).
 */
export declare function computeHelperLinePrimitives(chartData: PptxChartData, layout: PlotLayout, range: ValueRange, catCount: number, options: HelperLineOptions): Array<SvgLine | SvgRect>;
//# sourceMappingURL=chart-helper-lines.d.ts.map