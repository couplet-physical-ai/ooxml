import type { ViewerController, ViewerState } from './controller.js';
import type { VisioPageSetupCommand } from './page-setup-action.js';
import { ViewerPageSetupDialog } from './viewer-page-setup-dialog.js';
import { ViewerRulerGrid } from './viewer-ruler-grid.js';
import { ViewerSnapGlue } from './viewer-snap-glue.js';
type Edit = (run: () => Promise<void>, message: string) => void;
/**
 * Design > Page Setup and Backgrounds, File > Page Setup and View > Page Breaks. Every change is
 * one source-backed core edit, so undo and redo come from the document history; locks, formulas
 * and unmanaged background pages are refused by the core with its reason.
 */
export declare class ViewerPageSetup {
    #private;
    private readonly root;
    private readonly controller;
    private readonly edit;
    private readonly announce;
    readonly dialog: ViewerPageSetupDialog;
    /** View > Show > Ruler & Grid, and the page's grid and ruler values. */
    readonly rulerGrid: ViewerRulerGrid;
    /** View > Visual Aids > Snap & Glue. */
    readonly snapGlue: ViewerSnapGlue;
    constructor(root: ShadowRoot, controller: ViewerController, edit: Edit, announce: (message: string) => void);
    get pageBreaks(): boolean;
    run(command: VisioPageSetupCommand): void;
    wire(): () => void;
    render(state: ViewerState): void;
}
export {};
