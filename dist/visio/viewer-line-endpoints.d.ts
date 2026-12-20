import type { ViewerController, ViewerState } from './controller.js';
/** A preview-only endpoint gesture; release commits one source-backed core transaction. */
export declare class ViewerLineEndpoints {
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
