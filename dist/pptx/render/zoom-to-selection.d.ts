/** The smallest extent an object counts for (a zero-width line still has a box to fit). */
export declare const ZOOM_TO_SELECTION_MIN_SIZE = 12;
/** Room kept around the selection, in viewport pixels. */
export declare const ZOOM_TO_SELECTION_PADDING = 96;
/** An axis-aligned box in slide coordinates. */
export interface SelectionZoomBounds {
    readonly minX: number;
    readonly minY: number;
    readonly maxX: number;
    readonly maxY: number;
}
/** The box around `elements`, each at least the minimum size; null for none. */
export declare function selectionZoomBounds(elements: readonly {
    x: number;
    y: number;
    width: number;
    height: number;
}[]): SelectionZoomBounds | null;
/**
 * The user zoom (1 is "fit", see `viewer-zoom-store`) that fits `bounds` in a viewport of
 * `viewport` pixels, given the viewport's fit scale; clamped to the zoom range.
 */
export declare function zoomToSelectionScale(bounds: SelectionZoomBounds, viewport: {
    width: number;
    height: number;
}, fitScale: number): number;
/**
 * The scroll position that centres `bounds` in the scrolling wrapper once the slide is drawn at
 * `editorScale` (fit scale times user zoom), with the slide's canvas at `canvasOffset` inside it.
 */
export declare function selectionScrollTarget(bounds: SelectionZoomBounds, editorScale: number, canvasOffset: {
    left: number;
    top: number;
}, wrapper: {
    width: number;
    height: number;
}): {
    left: number;
    top: number;
};
//# sourceMappingURL=zoom-to-selection.d.ts.map