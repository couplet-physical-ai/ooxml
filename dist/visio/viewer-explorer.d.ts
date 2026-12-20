import type { ViewerController, ViewerState } from './controller.js';
import { ViewerDialog } from './viewer-dialog.js';
/**
 * View > Task Panes > Drawing Explorer: a tree of the drawing's pages and, for the current page,
 * its layers, shapes (with group members) and masters. Activating a page shows it; a shape,
 * layer or master selects the matching top-level shapes. Names are plain text.
 */
export declare class ViewerExplorer {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    readonly dialog: ViewerDialog;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void);
    open(): void;
    render(state: ViewerState): void;
}
