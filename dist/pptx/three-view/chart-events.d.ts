/**
 * Maps `<pptx-three-view>`'s chart events onto a binding's chart-part
 * selection and value-commit paths, the SAME ones its 2D SVG mark interaction
 * uses, so the chart inspector and undo history react to a 3D mark exactly
 * as they do to a 2D one.
 *
 * Each binding supplies a {@link Chart3DSelectionBridge} (its own selection
 * store and update path) and forwards the element's events to
 * {@link handleThreeViewChartEvent}; everything that decides what a click or
 * drag means lives here.
 *
 * @module three-view/chart-events
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { ChartPartRef } from '../render/chart-view-model.js';
import type { ThreeViewDragDetail, ThreeViewState } from './types.js';
/** DOM event names `<pptx-three-view>` dispatches. */
export declare const THREE_VIEW_EVENTS: {
    readonly state: 'pptx-three-state';
    readonly select: 'pptx-three-select';
    readonly drag: 'pptx-three-drag';
};
/** `detail` of a `pptx-three-select` event. */
export interface ThreeViewSelectDetail {
    part: ChartPartRef | null;
}
/** `detail` of a `pptx-three-state` event. */
export interface ThreeViewStateDetail {
    state: ThreeViewState;
}
/** A binding's chart selection + commit path, as seen by one chart element. */
export interface Chart3DSelectionBridge {
    /** The chart element's id (selection scope). */
    elementId: string;
    /** The committed chart data a value drag is applied to. */
    chartData: PptxChartData | undefined;
    /** `false` on read-only mounts (thumbnails, sorter, presenter): they never touch the selection. */
    canSelect: boolean;
    /** Id of the element the current chart-part selection belongs to, or `null`. */
    selectedElementId: string | null;
    setSelection: (selection: {
        elementId: string;
        part: ChartPartRef;
    } | null) => void;
    /** Live value for the on-canvas drag badge; `null` clears it. */
    setDragValue?: (value: number | null) => void;
    /** Commit new chart data through the history-tracked update path; omit when not editable. */
    commitChartData?: (next: PptxChartData) => void;
}
/** Apply a 3D mark selection (or a click on empty space) to the binding's selection. */
export declare function applyChart3DSelect(bridge: Chart3DSelectionBridge, part: ChartPartRef | null): void;
/** Apply a 3D value drag: `move` drives the badge only, `commit` writes the data once. */
export declare function applyChart3DDrag(bridge: Chart3DSelectionBridge, detail: ThreeViewDragDetail): void;
/**
 * Route one `pptx-three-select` / `pptx-three-drag` event to the bridge.
 * Returns `true` when the event was a chart event (and was handled).
 */
export declare function handleThreeViewChartEvent(event: Event, bridge: Chart3DSelectionBridge): boolean;
/** The state carried by a `pptx-three-state` event, or `null` for any other event. */
export declare function threeViewStateOf(event: Event): ThreeViewState | null;
//# sourceMappingURL=chart-events.d.ts.map