import { type VisioArrangement } from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller.js';
/** Arrangement controls submit one core-planned batch; the source transaction proves support. */
export declare class ViewerArrangement {
    #private;
    private readonly root;
    private readonly controller;
    private readonly edit;
    constructor(root: ShadowRoot, controller: ViewerController, edit: (run: () => Promise<void>, message: string) => void);
    run(action: VisioArrangement): void;
    /** Returns whether Position can open for distribution even when rotation is unavailable. */
    render(state: ViewerState): boolean;
}
