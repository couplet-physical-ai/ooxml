import type { ViewerController, ViewerState } from './controller.js';
import type { VisioFormattingAction } from './ribbon-action.js';
/** Selection-aware ribbon presentation; all writes go through the controller's edit worker. */
export declare class ViewerFormatting {
    #private;
    private readonly root;
    private readonly controller;
    private readonly edit;
    constructor(root: ShadowRoot, controller: ViewerController, edit: (run: () => Promise<void>, success: string) => void);
    /** A ribbon tab was built: look the controls up again and give the combos their options. */
    ribbonBuilt(): void;
    run(action: VisioFormattingAction): void;
    render(state: ViewerState): void;
}
