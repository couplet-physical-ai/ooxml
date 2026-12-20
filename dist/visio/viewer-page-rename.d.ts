import type { ViewerController, ViewerState } from './controller.js';
type Dialog = HTMLElement & {
    open: boolean;
    show(): void;
    close(): void;
};
/** Rename draft uses the shared modal; page/name/reference semantics stay in core. */
export declare class ViewerPageRename {
    #private;
    private readonly controller;
    readonly dialog: Dialog;
    readonly input: HTMLInputElement;
    readonly error: HTMLElement;
    constructor(root: ShadowRoot, controller: ViewerController);
    show(): void;
    close(): void;
    render(state: ViewerState): void;
}
export {};
