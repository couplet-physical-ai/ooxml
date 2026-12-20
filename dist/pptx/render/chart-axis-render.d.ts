import type { PptxChartAxisFormatting } from 'ooxml-core/pptx';
import type { PlotLayout, SvgLine, SvgText, ValueRange } from './chart-view-model.js';
/**
 * Build primary value-axis gridlines + left-side labels, honouring log scale and
 * display units. When neither is active the output is identical (same tick count,
 * coordinates, and label text) to `buildGridlinesAndLabels`, so the linear default
 * path is unchanged.
 */
export declare function buildPrimaryAxis(range: ValueRange, layout: PlotLayout, axis: PptxChartAxisFormatting | undefined, axisX?: number, 
/**
 * `false` keeps the axis line, tick marks and labels but draws no major
 * gridlines: `c:majorGridlines` absent on the axis (the caller decides via
 * `shouldRenderMajorGridlines`; defaults to drawn for legacy callers).
 */
showMajorGridlines?: boolean, 
/** The crossing category axis runs `maxMin`: PowerPoint moves the labels' end with it. */
categoriesReversed?: boolean): {
    gridlines: SvgLine[];
    axisLabels: SvgText[];
};
/**
 * Build secondary (right-side) value-axis gridlines + labels. Labels sit just
 * to the right of `plotRight`; gridlines span the plot like the primary ones
 * but in a lighter dashed style. Logarithmic ranges emit power-of-base ticks.
 */
export declare function buildSecondaryAxis(range: ValueRange, layout: PlotLayout, axis: PptxChartAxisFormatting | undefined, axisX?: number, 
/** As on {@link buildPrimaryAxis}: `false` when `c:majorGridlines` is absent. */
showMajorGridlines?: boolean): {
    gridlines: SvgLine[];
    axisLabels: SvgText[];
};
//# sourceMappingURL=chart-axis-render.d.ts.map