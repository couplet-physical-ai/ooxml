/**
 * Axis lines with the line formats a plain SVG line cannot draw: gradient
 * lines, compound (double, thick-thin, triple) lines and begin / end arrows.
 *
 * The axis builders tag each axis line with its axis id (`SvgLine.axisLine`);
 * this pass draws the decorated line into an effect image placed above the
 * gridlines and below the marks, hides the plain line (kept for hit-testing),
 * and strips the tags so the bindings never see them.
 *
 * @module render/chart-format/chart-format-render-lines
 */
import type { PptxChartData, PptxChartElementLine } from 'ooxml-core/pptx';
import type { ChartViewModel } from '../chart-view-model-types.js';
/** Whether a line format needs more than a plain SVG line. */
export declare function needsLineDecoration(line: PptxChartElementLine | undefined): boolean;
/**
 * The decorated line `from` -> `to` (begin -> end) as markup: gradient or
 * solid paint, compound strokes and arrow heads.
 */
export declare function decoratedLineMarkup(from: {
    x: number;
    y: number;
}, to: {
    x: number;
    y: number;
}, line: PptxChartElementLine, fallbackColor: string, fallbackWidth: number): string;
/**
 * Draw the decorated axis lines of `data` (markup returned, original lines
 * hidden) and strip every axis-line tag from `vm`. Returns the markup to
 * paint above the gridlines, or `''`.
 */
export declare function decorateAxisLines(vm: ChartViewModel, data: PptxChartData | undefined): {
    vm: ChartViewModel;
    markup: string;
};
//# sourceMappingURL=chart-format-render-lines.d.ts.map