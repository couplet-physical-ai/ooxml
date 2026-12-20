import type { ViewerController, ViewerState } from './controller.js';
import { type PaneSection } from './format-pane-view.js';
import type { VisioFormattingAction } from './ribbon-action.js';
import { type ViewerColorMenus } from './viewer-color-menus.js';
/**
 * Visio's Format Shape task pane (the Shape Styles launcher, the Fill, Line and Effects menus'
 * options commands and the shape menu's Format Shape): Fill (none or solid, colour, transparency,
 * pattern and its background), Line (colour, transparency, width, dash, cap, rounding and line
 * ends) and Effects (shadow, glow, soft edges, reflection). It follows the selection, and every
 * change is applied at once as one undoable `format-shape` edit per shape, through the same
 * action the ribbon uses.
 */
export declare class ViewerFormatPane {
    #private;
    private readonly root;
    private readonly controller;
    private readonly colors;
    private readonly run;
    private readonly reveal;
    private readonly announce;
    constructor(root: ShadowRoot, controller: ViewerController, colors: ViewerColorMenus, run: (action: VisioFormattingAction) => void, reveal: () => void, announce: (message: string) => void);
    /** Show the pane, at `section` when given; it explains itself when nothing can be formatted. */
    show(section?: PaneSection): void;
    wire(): () => void;
    render(state: ViewerState): void;
}
