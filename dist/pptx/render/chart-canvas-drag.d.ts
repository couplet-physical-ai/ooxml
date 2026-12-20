/**
 * chart-canvas-drag.ts: the framework-neutral half of direct on-canvas chart
 * editing - the value-drag state machine, the hit-target stylesheet, and the
 * selected-part highlight.
 *
 * Every binding's chart projector already emits the `data-chart-*` hit-testing
 * attributes (`chartPartToAttrs`), and the shared view model already carries
 * the inversion data (`ChartViewModel.valueDrag`). What was missing outside
 * React / Vue / Angular was the small amount of glue between a pointer and a
 * new `PptxChartData`, which those three had each written for themselves. It is
 * pure DOM plus arithmetic - no framework touches it - so it lives here and the
 * bindings keep only their own reactive plumbing.
 *
 * The drag is deliberately modelled as an immutable-ish record the caller owns:
 * a binding stores the state wherever its framework prefers (a `let`, a ref, a
 * signal) and calls {@link advanceChartValueDrag} per pointermove. Nothing here
 * subscribes to events, so it is equally usable from an effect, a composable, a
 * Svelte action or a plain DOM listener.
 *
 * @module chart-canvas-drag
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { ChartPartRef, ChartValueDrag, ChartViewModel } from './chart-view-model.js';
/**
 * Minimum pointer travel (px) before a mark press becomes a value drag.
 *
 * Without a threshold every click on a bar would commit a (tiny) value change,
 * so a user could not select a mark without editing it.
 */
export declare const CHART_DRAG_THRESHOLD_PX = 3;
/**
 * Inject the (singleton) interaction stylesheet for chart part hit targets.
 *
 * The projectors emit the hit-target attributes unconditionally, but the marks
 * stay pointer-transparent until a root carries `pptx-chart-interactive`, so
 * charts on thumbnails and export surfaces cannot be grabbed.
 */
export declare function ensureChartInteractionStyles(): void;
/** Class a chart root carries while its marks are grabbable. */
export declare const CHART_INTERACTIVE_CLASS = "pptx-chart-interactive";
/** Class marking the currently selected mark. */
export declare const CHART_PART_SELECTED_CLASS = "pptx-chart-part-selected";
/**
 * Whether `node` sits inside a chart root that is currently armed for mark
 * interaction (carries {@link CHART_INTERACTIVE_CLASS}).
 *
 * The 2D marks get this gate for free from the stylesheet above (they are
 * pointer-transparent until the root is armed). A 3D scene's WebGL canvas has
 * no such CSS gate, so its pointer wiring asks this instead, keeping "is a
 * mark press the scene's or the stage's?" a single decision every binding
 * already makes by toggling the one class.
 */
export declare function isChartInteractionArmed(node: Element | null | undefined): boolean;
/**
 * Re-apply the selected-part highlight class inside `root`.
 *
 * Called after every render: the projectors re-create the SVG marks on each
 * chart change, which drops DOM-only classes. A null `part` only clears.
 */
export declare function applyChartPartHighlight(root: Element | null, part: ChartPartRef | null): void;
/** State of an in-flight data-point value drag. Owned by the calling binding. */
export interface ChartValueDragState {
    part: ChartPartRef;
    drag: ChartValueDrag;
    svgHeight: number;
    startClientY: number;
    /** View-box Y of the point's value at drag start; the drag tracks deltas from here. */
    anchorViewY: number;
    baseChartData: PptxChartData;
    /** Whether the pointer has passed {@link CHART_DRAG_THRESHOLD_PX}. */
    moved: boolean;
    /** Most recent previewed data, or null while the drag is still a click. */
    lastData: PptxChartData | null;
}
/**
 * Start a value drag on a data-point mark, or return `null` when the press is
 * not on something draggable (a legend swatch, a series line, an axis, or a
 * chart kind whose marks have no single-value meaning - stacked bars sit on
 * running sums, so dragging one would not track the pointer).
 *
 * The view model MUST be built from the COMMITTED chart data, not from a
 * preview, or the axis rescales under the pointer mid-drag and the mark runs
 * away from the cursor.
 */
export declare function beginChartValueDrag(params: {
    part: ChartPartRef;
    viewModel: ChartViewModel;
    chartData: PptxChartData;
    clientY: number;
}): ChartValueDragState | null;
/** Result of one pointermove during a value drag. */
export interface ChartValueDragStep {
    /** The chart data with the dragged point's new value applied. */
    chartData: PptxChartData;
    /** The new value, for the floating mid-drag badge. */
    value: number;
}
/**
 * Advance an in-flight drag to the pointer's current Y.
 *
 * Returns `null` (leaving `state` untouched) while the press is still inside
 * the click threshold or the SVG has no measurable height. Otherwise MUTATES
 * `state.moved` / `state.lastData` and returns the step, so the caller can
 * preview it and commit `state.lastData` once on release.
 *
 * `svgHeight` is the rendered pixel height of the chart's `<svg>`; the drag is
 * scaled by it because the view model is in view-box units and the element is
 * itself inside the slide's zoom transform.
 */
export declare function advanceChartValueDrag(state: ChartValueDragState, clientY: number, svgHeight: number): ChartValueDragStep | null;
//# sourceMappingURL=chart-canvas-drag.d.ts.map