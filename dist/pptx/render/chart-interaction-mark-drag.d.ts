/**
 * chart-interaction-mark-drag.ts: begin/advance state machine for dragging a
 * pie/doughnut slice, radar vertex, or stacked/percentStacked segment.
 *
 * `chart-canvas-drag.ts` already provides this shape of glue
 * (`beginChartValueDrag`/`advanceChartValueDrag`) for clustered
 * bar/line/scatter/bubble marks, whose drag tracks a vertical PIXEL DELTA
 * against `ChartViewModel.valueDrag`. The mark kinds this module covers have
 * no single vertical value axis: a pie slice's value follows an ANGLE, a
 * radar vertex a RADIAL distance, and a stacked segment a cumulative value
 * with a per-drag baseline. All three need the pointer's ABSOLUTE position in
 * the chart's SVG view-box, not a delta, so this is a parallel state machine
 * rather than an extension of the existing one.
 *
 * @module chart-interaction-mark-drag
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { ChartMarkDragGeometry } from './chart-interaction.js';
import type { ChartPartRef } from './chart-view-model.js';
/** Structural view of `Element.getBoundingClientRect()`, no DOM lib dependency. */
export interface ChartClientRect {
    left: number;
    top: number;
    width: number;
    height: number;
}
/**
 * Map a client-space pointer position into the chart's SVG view-box units,
 * given the rendered `<svg>`'s bounding rect.
 */
export declare function clientPointToViewBox(clientX: number, clientY: number, rect: ChartClientRect, svgWidth: number, svgHeight: number): {
    x: number;
    y: number;
};
/** State of an in-flight mark drag. Owned by the calling binding. */
export interface ChartMarkDragState {
    part: ChartPartRef;
    geometry: ChartMarkDragGeometry;
    svgWidth: number;
    svgHeight: number;
    baseChartData: PptxChartData;
    startClientX: number;
    startClientY: number;
    /** Whether the pointer has passed {@link CHART_DRAG_THRESHOLD_PX}. */
    moved: boolean;
    /** Most recent previewed data, or null while the drag is still a click. */
    lastData: PptxChartData | null;
}
/**
 * Start a mark drag, or return `null` when there is no geometry for this part
 * (not a draggable mark kind, or the press was not on a `dataPoint`).
 */
export declare function beginChartMarkDrag(params: {
    part: ChartPartRef;
    geometry: ChartMarkDragGeometry | null;
    chartData: PptxChartData;
    svgWidth: number;
    svgHeight: number;
    clientX: number;
    clientY: number;
}): ChartMarkDragState | null;
/** Result of one pointermove during a mark drag. */
export interface ChartMarkDragStep {
    /** The chart data with the dragged point's new value applied. */
    chartData: PptxChartData;
    /** The new value, for the floating mid-drag badge. */
    value: number;
}
/**
 * Advance an in-flight mark drag to the pointer's current client position.
 *
 * Returns `null` (leaving `state` untouched) while the press is still inside
 * the click threshold or `rect` is not measurable. Otherwise MUTATES
 * `state.moved` / `state.lastData` and returns the step, so the caller can
 * preview it and commit `state.lastData` once on release.
 */
export declare function advanceChartMarkDrag(state: ChartMarkDragState, clientX: number, clientY: number, rect: ChartClientRect): ChartMarkDragStep | null;
//# sourceMappingURL=chart-interaction-mark-drag.d.ts.map