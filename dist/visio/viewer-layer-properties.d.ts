import type { ViewerController, ViewerState } from './controller.js';
import { ViewerDialog } from './viewer-dialog.js';
/**
 * Home > Editing > Layers > Layer Properties, as Visio's dialog: one row per layer of the page
 * (and of its background pages) with its shape count, Visible, Print and Lock boxes and colour.
 * OK saves the changed flags as one `set-layer-properties` edit. A read-only drawing can still
 * show or hide layers here, for this view only.
 */
export declare class ViewerLayerProperties {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    readonly dialog: ViewerDialog;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void);
    open(): void;
    render(state: ViewerState): void;
}
