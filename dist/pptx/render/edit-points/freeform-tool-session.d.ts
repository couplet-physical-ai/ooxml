/**
 * `FreeformToolSession`: the click-to-place drawing gesture of the Freeform:
 * Shape and Curve tools as a framework-free state machine. A binding shows a
 * transparent capture layer over the slide while the tool is armed, forwards
 * pointer / double-click / key events in SLIDE pixels, draws `view()`, and
 * inserts the element handed to `onCommit`.
 *
 * Gestures (matching PowerPoint):
 *  - click to place a point (Freeform: a corner; Curve: a smooth point);
 *  - Freeform only: press and drag to draw a freehand run;
 *  - click the start point to close the shape and finish;
 *  - double-click or Enter to finish an open shape;
 *  - Escape finishes what has been drawn (or cancels a lone point);
 *  - Backspace removes the last placed point.
 *
 * @module render/edit-points/freeform-tool-session
 */
import type { ShapePptxElement } from 'ooxml-core/pptx';
import type { FreeformToolKind, FreeformToolVertex } from './freeform-tool-geometry.js';
export interface FreeformToolSessionOptions {
    tool: FreeformToolKind;
    /** Insert the finished shape. */
    onCommit: (element: ShapePptxElement) => void;
    /** The gesture ended without a shape (and the tool should disarm). */
    onCancel: () => void;
    /** The preview changed; re-render. */
    onChange?: () => void;
}
/** What a binding draws while a drawing tool is armed. */
export interface FreeformToolView {
    /** The outline so far, including the rubber band to the pointer. */
    previewD: string;
    strokeWidth: number;
    /** The start-point marker (click it to close), once there is a start. */
    start: {
        x: number;
        y: number;
        size: number;
        armed: boolean;
    } | null;
}
export declare class FreeformToolSession {
    private readonly options;
    private vertices;
    private hover;
    private press;
    private ended;
    private scale;
    constructor(options: FreeformToolSessionOptions);
    get tool(): FreeformToolKind;
    get isEnded(): boolean;
    /** Placed points so far (slide px). */
    get points(): readonly FreeformToolVertex[];
    /** Tell the session the editor zoom, so hit radii stay constant on screen. */
    setScale(scale: number): void;
    private px;
    private nearStart;
    private changed;
    pointerDown(p: {
        x: number;
        y: number;
        button?: number;
    }): void;
    pointerMove(p: {
        x: number;
        y: number;
    }): void;
    pointerUp(): void;
    /** Double-click: finish the open shape. */
    doubleClick(): void;
    /** Returns whether the key was consumed. */
    keyDown(key: string): boolean;
    /** End the gesture: insert the shape, or cancel when there is none. */
    finish(closed: boolean): void;
    /** Abandon the gesture without inserting anything. */
    cancel(): void;
    view(): FreeformToolView;
}
//# sourceMappingURL=freeform-tool-session.d.ts.map