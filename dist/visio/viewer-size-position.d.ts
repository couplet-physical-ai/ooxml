import type { ViewerController, ViewerState } from './controller.js';
/** Static presentation only; source quantities and edit conversion belong to core. */
export declare function createSizePosition(doc: Document): HTMLElement;
/** One committed numeric field creates one strict selection transaction. */
export declare class ViewerSizePosition {
    #private;
    private readonly controller;
    private readonly checked;
    constructor(root: ShadowRoot, controller: ViewerController, checked: (open: boolean) => void);
    get open(): boolean;
    toggle(open?: boolean): void;
    wire(): () => void;
    render(state: ViewerState): void;
}
