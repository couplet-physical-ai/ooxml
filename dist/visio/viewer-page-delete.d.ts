import type { ViewerController, ViewerState } from './controller.js';
type Dialog = HTMLElement & {
    open: boolean;
    show(): void;
    close(): void;
};
/** Confirm deleting a stable page ID; core owns dependencies and replacement-page semantics. */
export declare class ViewerPageDelete {
    #private;
    private readonly controller;
    readonly dialog: Dialog;
    readonly message: HTMLElement;
    readonly error: HTMLElement;
    constructor(root: ShadowRoot, controller: ViewerController);
    show(): void;
    close(): void;
    render(state: ViewerState): void;
}
export {};
