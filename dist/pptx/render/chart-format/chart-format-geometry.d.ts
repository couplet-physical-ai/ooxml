/**
 * Geometry the chart Format hit-test and renderer share: text boxes, the
 * plot rectangle and the axis an axis-label list belongs to.
 *
 * @module render/chart-format/chart-format-geometry
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { ChartViewModel, SvgText } from '../chart-view-model-types.js';
/** Approximate box of an SVG text node (no layout available in pure code). */
export declare function chartTextBox(text: SvgText, pad?: number): {
    left: number;
    top: number;
    right: number;
    bottom: number;
};
/** The plot rectangle, from the gridlines (or the axis label band when there are none). */
export declare function chartPlotBounds(vm: ChartViewModel): {
    left: number;
    right: number;
    top: number;
    bottom: number;
} | undefined;
/** Index in `data.axes` of the n-th visible axis of `types`, or -1. */
export declare function chartAxisIndex(data: PptxChartData, types: readonly string[], nth?: number): number;
//# sourceMappingURL=chart-format-geometry.d.ts.map