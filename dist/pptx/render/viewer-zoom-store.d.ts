import type { ViewerCommandStore } from './viewer-store.js';
export interface ViewerZoomState {
    /** The user's zoom factor. 1 means "fit to viewport", not "100% of natural size". */
    zoom: number;
    /** Positive fit-to-viewport factor measured by the binding's canvas. */
    fitScale: number;
    /** True once the user has zoomed explicitly, false while following the viewport. */
    manual: boolean;
}
export type ViewerZoomCommand = {
    type: 'zoom-in';
} | {
    type: 'zoom-out';
}
/** Jump to an explicit user factor (clamped). Marks the zoom manual. */
 | {
    type: 'set-zoom';
    zoom: number;
}
/** Back to 1x the fit scale, and no longer manual. */
 | {
    type: 'zoom-to-fit';
}
/** Report a newly measured viewport fit factor. Never marks the zoom manual. */
 | {
    type: 'set-fit-scale';
    fitScale: number;
};
export declare const DEFAULT_VIEWER_ZOOM_STATE: ViewerZoomState;
export declare function reduceViewerZoom(state: ViewerZoomState, command: ViewerZoomCommand): ViewerZoomState;
export type ViewerZoomStore = ViewerCommandStore<ViewerZoomState, ViewerZoomCommand>;
export declare function createViewerZoomStore(initial?: Partial<ViewerZoomState>): ViewerZoomStore;
/** On-screen scale: the user factor applied on top of the viewport fit. */
export declare function effectiveZoomScale(state: ViewerZoomState): number;
/**
 * The user factor as a whole percentage, for a zoom readout.
 *
 * Takes the factor rather than the whole state so a binding can derive it from
 * just the `zoom` slice it subscribed to, instead of having to depend on (and
 * be re-rendered by) the rest of the zoom state.
 */
export declare function viewerZoomPercent(zoom: number): number;
//# sourceMappingURL=viewer-zoom-store.d.ts.map