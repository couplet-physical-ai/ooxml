import type { ViewerController, ViewerState } from './controller.js';
/**
 * The Width and Height boxes in the Size group of the Shape, Picture and Container Format tabs.
 * Each commits one resize of the selected shape through the same core command the Size & Position
 * pane uses, so the two always agree.
 */
export declare class ViewerInlineSize {
    #private;
    private readonly root;
    private readonly controller;
    constructor(root: ShadowRoot, controller: ViewerController);
    wire(): () => void;
    inputs(): HTMLInputElement[];
    render(state: ViewerState, committed?: boolean): void;
}
