import type { ViewerController, ViewerState } from './controller.js';
/** A source-backed rotation gesture; previews never mutate the model or history. */
export declare class ViewerRotationHandle {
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
