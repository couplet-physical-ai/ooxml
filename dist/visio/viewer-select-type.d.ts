import type { ViewerController, ViewerState } from './controller.js';
import { ViewerDialog } from './viewer-dialog.js';
/**
 * Home > Editing > Select > Select by Type: select the page's shapes by shape type, by layer or
 * by master. Selection only: nothing is edited, so this works on read-only drawings too.
 */
export declare class ViewerSelectType {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    readonly dialog: ViewerDialog;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void);
    open(): void;
    render(state: ViewerState): void;
}
