/** The Edit Points target id on (or above) the element an event hit. */
export declare function readEditPointsTarget(eventTarget: EventTarget | null): string | null;
/**
 * A viewport (client) position as slide pixels, given the overlay element
 * that spans exactly the slide (its on-screen rect already includes zoom).
 */
export declare function clientToSlidePoint(overlay: Element, clientX: number, clientY: number, slideWidth: number, slideHeight: number): {
    x: number;
    y: number;
};
/** The pointer fields a session reads, from a DOM mouse / pointer event. */
export interface OverlayPointerEventLike {
    clientX: number;
    clientY: number;
    button: number;
    ctrlKey: boolean;
    metaKey: boolean;
    target: EventTarget | null;
}
/** Build the session input for `event` over `overlay`. */
export declare function overlayPointerInput(event: OverlayPointerEventLike, overlay: Element, slideWidth: number, slideHeight: number): {
    x: number;
    y: number;
    clientX: number;
    clientY: number;
    button: number;
    ctrlKey: boolean;
    metaKey: boolean;
    target: string | null;
};
/** Anything with a `keyDown(key)` that says whether it consumed the key. */
export interface OverlayKeyHandler {
    keyDown(key: string): boolean;
}
/**
 * Route key presses to `handler` in the CAPTURE phase on `target` (the window
 * by default), stopping every key it consumes before the editor's shortcut
 * handler sees it. Keys typed into a text field are left alone. Returns the
 * detach function.
 */
export declare function attachOverlayKeyboard(handler: OverlayKeyHandler, target?: Pick<Window, 'addEventListener' | 'removeEventListener'>): () => void;
//# sourceMappingURL=edit-points-dom.d.ts.map