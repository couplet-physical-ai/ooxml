import { type VisioSnapGlue } from 'ooxml-core/visio';
import type { ViewerController, ViewerState } from './controller.js';
import { ViewerDialog } from './viewer-dialog.js';
/**
 * View > Visual Aids > Snap & Glue, as Visio's dialog: whether snapping and gluing are active and
 * what they snap and glue to. OK saves the drawing's DocumentSettings as one `set-snap-glue`
 * edit. This editor acts on Snap (grid and guides), Glue and Glue to connection points; the
 * other choices are saved for Visio and say so in the dialog. View > Dynamic Grid stays a
 * per-viewer toggle and is not in this dialog.
 */
export declare class ViewerSnapGlue {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    readonly dialog: ViewerDialog;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void);
    /** The drawing's settings, or Visio's defaults without a drawing. */
    settings(state?: ViewerState): VisioSnapGlue;
    show(): void;
    wire(): () => void;
    render(state: ViewerState): void;
}
