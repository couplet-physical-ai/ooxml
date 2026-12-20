/**
 * Which chart element a click on a rendered chart landed on, so a chart
 * Format pane (and Chart Format > Current Selection) can target it the way
 * PowerPoint does: a series, an axis, its gridlines, the legend, the title,
 * the data labels, the plot area or the chart area.
 *
 * Data marks and the title carry `data-chart-part` in every binding, so they
 * are read off the event path. Everything else is found geometrically from
 * the chart's view model (the same one each binding paints), which keeps
 * this decision in one place instead of tagging five renderers.
 *
 * @module render/chart-format/chart-format-hit-test
 */
import type { PptxChartData, PptxChartFormatTargetKey, PptxElement } from 'ooxml-core/pptx';
import type { ChartPathEvent } from '../chart-event-target.js';
import type { ChartViewModel } from '../chart-view-model.js';
export { chartAxisIndex, chartPlotBounds, chartTextBox } from './chart-format-geometry.js';
/** A point in the chart's SVG (view-box) coordinates. */
export interface ChartPoint {
    x: number;
    y: number;
}
/**
 * The element at `point` (SVG coordinates) of a chart whose view model is
 * `vm`. Never returns a target the model lacks (a missing axis falls through
 * to the plot area).
 */
export declare function chartFormatTargetAtPoint(vm: ChartViewModel, data: PptxChartData, point: ChartPoint): PptxChartFormatTargetKey;
/** What a chart Format hit-test needs from a DOM event. */
export interface ChartFormatPointerEvent extends ChartPathEvent {
    readonly clientX: number;
    readonly clientY: number;
}
/** Map a client point into `svg`'s view-box coordinates. */
export declare function clientToChartPoint(svg: SVGSVGElement, clientX: number, clientY: number, vm: Pick<ChartViewModel, 'svgWidth' | 'svgHeight'>): ChartPoint;
/**
 * The chart element an event on a rendered chart targets. `host` is the
 * chart's wrapper (any ancestor of its `<svg>`), `element` the chart element.
 * Every binding's click, double-click and context-menu handlers call this.
 */
export declare function chartFormatTargetFromEvent(event: ChartFormatPointerEvent, host: Element | null | undefined, element: PptxElement | null | undefined): PptxChartFormatTargetKey;
//# sourceMappingURL=chart-format-hit-test.d.ts.map