import type { ViewerController, ViewerState } from './controller.js';
type Dialog = HTMLElement & {
    open: boolean;
    show(): void;
    close(): void;
};
/** Page-order draft on the shared modal. Core applies the complete permutation atomically. */
export declare class ViewerPageOrder {
    #private;
    private readonly controller;
    readonly dialog: Dialog;
    readonly list: HTMLSelectElement;
    readonly error: HTMLElement;
    constructor(root: ShadowRoot, controller: ViewerController);
    show(): void;
    close(): void;
    render(state: ViewerState): void;
}
export {};
