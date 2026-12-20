import type { ViewerController } from './controller.js';
import { ViewerZoomGesture } from './viewer-zoom-gesture.js';
/**
 * Two-finger pinch zoom around the midpoint with simultaneous two-finger pan. It runs before the
 * one-pointer shape and marquee gestures and, once a second finger lands, takes the pointers over.
 * The pinch previews through `zoom`, the canvas's interactive zoom, and renders when it ends.
 */
export declare class ViewerTouchGestures {
    #private;
    private readonly viewport;
    private readonly controller;
    private readonly options;
    readonly zoom: ViewerZoomGesture;
    constructor(viewport: HTMLElement, controller: ViewerController, options: {
        active(): boolean;
        cancelSingle(): void;
    });
    get pinching(): boolean;
    wire(): () => void;
}
