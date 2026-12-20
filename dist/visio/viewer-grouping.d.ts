import type { ViewerController, ViewerState } from './controller.js';
type Operation = 'group' | 'ungroup';
/** Group and Ungroup availability; the controller owns the transaction and new selection. */
export declare class ViewerGrouping {
    private readonly root;
    private readonly controller;
    private readonly edit;
    constructor(root: ShadowRoot, controller: ViewerController, edit: (run: () => Promise<void>, message: string) => void);
    private reason;
    run(operation: Operation): void;
    render(state: ViewerState): void;
}
export {};
