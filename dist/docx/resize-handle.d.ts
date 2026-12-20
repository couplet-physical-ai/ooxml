export interface ResizeHandleOptions {
    /** Whether the document takes edits now. */
    editable(): boolean;
    /** The drawing's size in CSS pixels when the drag starts. */
    size(): {
        width: number;
        height: number;
    };
    /** The smallest width and height, in CSS pixels. */
    min: number;
    /** The widest the drawing may become. */
    maxWidth?(): number;
    /** Whether the aspect ratio is kept for this move (pictures always; charts with Shift). */
    keepRatio(event: PointerEvent): boolean;
    /** The element whose drawn and layout widths give the zoom factor. */
    zoomOf(): HTMLElement;
    /** Shows the size being dragged to. */
    preview(width: number, height: number): void;
    /** Applies the final size; only called when it changed. */
    commit(width: number, height: number): void;
}
/** A handle element (`className`) that resizes a drawing by dragging. */
export declare function createResizeHandle(className: string, options: ResizeHandleOptions): HTMLElement;
