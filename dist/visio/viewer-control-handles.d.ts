import type { ViewerController, ViewerState } from './controller.js';
/**
 * Visio's yellow control handles of the selected shape (its Controls rows). Dragging one along
 * its free axis shows the handle at the pointer; release commits one `set-control` source edit,
 * which rewrites the row's X or Y and recomputes the geometry that follows it. A handle the core
 * cannot move (fixed on both axes, or driven by a formula) is drawn grey and says why.
 */
export declare class ViewerControlHandles {
    #private;
    private readonly viewport;
    private readonly controller;
    private readonly options;
    constructor(viewport: HTMLElement, controller: ViewerController, options: {
        active(): boolean;
        announce(message: string): void;
    });
    render(state: ViewerState): void;
    wire(): () => void;
}
