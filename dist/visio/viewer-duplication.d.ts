import type { ViewerController, ViewerState } from './controller.js';
/** Source duplication availability; the controller owns the transaction and new selection. */
export declare class ViewerDuplication {
    private readonly root;
    private readonly controller;
    private readonly edit;
    constructor(root: ShadowRoot, controller: ViewerController, edit: (run: () => Promise<void>, message: string) => void);
    private reason;
    run(): void;
    render(state: ViewerState): void;
}
