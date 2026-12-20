import type { ViewerController, ViewerState } from './controller.js';
import { ViewerDialog } from './viewer-dialog.js';
/**
 * Home > Editing > Layers > Assign to Layer: checkboxes for the page's layers (mixed membership
 * starts indeterminate and is kept unless changed) and a New layer field. OK commits one
 * `assign-layers` source edit, so assignment and new layers undo together.
 */
export declare class ViewerLayerAssign {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    readonly dialog: ViewerDialog;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void);
    open(): void;
    render(state: ViewerState): void;
}
