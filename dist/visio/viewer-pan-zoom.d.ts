import type { ViewerController } from './controller.js';
import type { ViewerZoomGesture } from './viewer-zoom-gesture.js';
/** Visio's Pan & Zoom window: a floating page thumbnail with the visible area outlined. */
export declare function createPanZoom(doc: Document): HTMLElement;
/**
 * Keeps the thumbnail and the visible-area rectangle in step with the drawing window, and pans
 * the drawing window from the thumbnail. The thumbnail is a DOM clone of the rendered page.
 */
export declare class ViewerPanZoom {
    #private;
    private readonly viewport;
    private readonly controller;
    private readonly zoom;
    private readonly checked;
    constructor(root: ShadowRoot, viewport: HTMLElement, controller: ViewerController, zoom: ViewerZoomGesture, checked: (open: boolean) => void);
    get open(): boolean;
    toggle(open?: boolean): void;
    wire(): () => void;
    /** Refresh the thumbnail when the page changed, then the visible-area rectangle. */
    render(): void;
}
