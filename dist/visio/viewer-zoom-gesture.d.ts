import type { ViewerController } from './controller.js';
import { type TouchPoint } from './viewer-touch-math.js';
/**
 * What a zoom keeps in place, as an immediate zoom did: `scroll` keeps the drawing window's
 * scroll offsets (the browser clamps them as the page shrinks), `point` keeps the page position
 * at `fraction` of the paper under the screen `point` (a pinch).
 */
export type ZoomAnchor = {
    readonly kind: 'scroll';
} | {
    readonly kind: 'point';
    readonly fraction: TouchPoint;
    readonly point: TouchPoint;
};
/** The drawing window measured when a gesture starts, in CSS pixels. */
export interface ZoomLayout {
    /** Screen position of the viewport's padding box. */
    readonly origin: TouchPoint;
    /** The viewport's client size (inside its scroll bars). */
    readonly client: TouchPoint;
    readonly padding: {
        readonly left: number;
        readonly right: number;
        readonly top: number;
        readonly bottom: number;
    };
    /** Paper size at zoom 1. */
    readonly page: TouchPoint;
}
/** The furthest the viewport scrolls at `zoom` (the paper and the viewport's padding). */
export declare function scrollRange(layout: ZoomLayout, zoom: number): TouchPoint;
/**
 * Screen position of the paper's top-left once a gesture at `target` has been rendered.
 * `clampAt` is the smallest zoom below the laid-out one that the gesture reached: every immediate
 * step kept the scroll offsets, and the smallest page clamped them the most.
 */
export declare function settledOrigin(layout: ZoomLayout, scroll: TouchPoint, target: number, clampAt: number | undefined, anchor: ZoomAnchor): TouchPoint;
/**
 * Interactive zoom (Ctrl+wheel, pinch, the zoom slider, the + and - keys). Re-rendering a large
 * page costs a style, layout and paint pass of every shape, so while the gesture runs the paper is
 * only scaled with a CSS transform, once per frame, to where the zoom will put it; when input
 * stops for `settleMs` (or the gesture ends) the controller takes the zoom and the page renders
 * once, so text, line widths and hit testing are exact again. The end zoom and scroll position are
 * those the immediate zoom reached.
 */
export declare class ViewerZoomGesture {
    #private;
    private readonly viewport;
    private readonly controller;
    private readonly settleMs;
    /**
     * Shows the previewed zoom elsewhere (the status bar's zoom slider) and moves what is drawn
     * outside the paper with it, after each preview frame.
     */
    onPreview: ((zoom: number) => void) | undefined;
    constructor(viewport: HTMLElement, controller: ViewerController, settleMs?: number);
    /** The zoom the user is looking at: a running gesture's, else the controller's. */
    get zoom(): number;
    /** Zoom to `zoom` interactively, keeping `anchor` in place. */
    zoomTo(zoom: number, anchor?: ZoomAnchor): void;
    /** Render the pending zoom now: the gesture ended, or something is about to use the page. */
    settle(): void;
    /** Any other zoom (a command, the host) replaces the gesture. */
    wire(): () => void;
}
