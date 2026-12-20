import { type VisioGridSteps } from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller.js';
import { ViewerDialog } from './viewer-dialog.js';
import type { RulerLook } from './viewer-ruler.js';
/**
 * View > Show > Ruler & Grid, as Visio's dialog: ruler subdivisions and zero point, and the grid's
 * spacing, minimum spacing and origin, each for the horizontal and the vertical axis. OK saves
 * the changed cells of the page as one `set-page-layout` edit. The canvas grid, Snap to Grid and
 * the rulers follow the page's values (`steps`, `look`).
 */
export declare class ViewerRulerGrid {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    readonly dialog: ViewerDialog;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void);
    /** Grid lines of the shown page at the current zoom, for the canvas and Snap to Grid. */
    steps(state?: ViewerState): VisioGridSteps;
    /** Where the rulers' zero is and how many subdivisions they show. */
    look(state?: ViewerState): RulerLook;
    show(): void;
    wire(): () => void;
    render(state: ViewerState): void;
}
