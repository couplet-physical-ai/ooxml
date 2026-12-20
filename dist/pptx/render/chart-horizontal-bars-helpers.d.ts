/**
 * chart-horizontal-bars-helpers.ts: geometry/fill helpers for the transposed
 * (horizontal) bar-chart builder, split out of `chart-horizontal-bars.ts` to
 * keep that file within the repo's ~300-LOC limit.
 *
 * @module chart-horizontal-bars-helpers
 */
import type { PptxChartAxisFormatting, PptxChartData, PptxChartSeries } from 'ooxml-core/pptx';
import type { PlotLayout, SvgLine, SvgText, ValueRange } from './chart-view-model.js';
/** Map a value onto the horizontal (x) axis: min at the left, max at the right. */
export declare function valueToX(val: number, range: ValueRange, leftX: number, rightX: number): number;
/**
 * Vertical value gridlines + tick labels below the plot, or above it when `labelsAtTop`
 * (the transposed value axis).
 * `showMajorGridlines` comes from `shouldRenderMajorGridlines`, as on the
 * column engine; gridlines take their line from `c:majorGridlines/c:spPr`.
 */
export declare function buildTransposedValueAxis(range: ValueRange, layout: PlotLayout, axis?: PptxChartAxisFormatting, showMajorGridlines?: boolean, labelsAtTop?: boolean): {
    gridlines: SvgLine[];
    axisLabels: SvgText[];
};
/** Left-anchored category labels, one per band, centred on the band; the first at the bottom unless `reversed`. */
export declare function buildSideCategoryLabels(categoryLabels: ReadonlyArray<string>, layout: PlotLayout, reversed?: boolean): SvgText[];
/**
 * Width, in px, of the widest category label at the given font size: how
 * much horizontal space a horizontal-bar chart's LEFT axis band must reserve
 * so its category text does not clip against the chart's own left edge (see
 * `leftAxisBand` in chart-view-model-layout.ts, which turns this into the
 * actual plot-area inset). Returns 0 for no labels, which leaves the default
 * numeric-axis inset unchanged.
 */
export declare function widestCategoryLabelWidth(categoryLabels: ReadonlyArray<string>, fontSize: number): number;
/** Per-category absolute totals (for percentStacked normalisation). */
export declare function categoryTotals(series: ReadonlyArray<PptxChartSeries>, catCount: number): number[];
/** Resolve the fill for one bar, honouring dPt overrides and varyColors. */
export declare function barFill(chartData: PptxChartData, series: PptxChartSeries, seriesIndex: number, pointIndex: number): string;
//# sourceMappingURL=chart-horizontal-bars-helpers.d.ts.map