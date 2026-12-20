import type { VisioPage } from 'ooxml-core/visio';
import { type VisioDataGraphicItem } from 'ooxml-core/visio/ui';
import { type ViewerController } from './controller.js';
import { InsertDialog } from './viewer-insert-dialog.js';
type Run = (action: () => Promise<void>, success: string) => void;
/**
 * Advanced Data Graphics: the Edit Data Graphic dialog. It lists the items of the first selected
 * shape (a display type, a Shape Data field and a place each); New and Edit open the item form,
 * Delete removes the item from every selected shape that has it.
 */
export declare class ViewerAdvancedGraphics {
    #private;
    private readonly controller;
    private readonly announce;
    private readonly run;
    private readonly targets;
    readonly dialog: InsertDialog;
    /** Opens the item form, empty for a new item. */
    onEdit: (item: VisioDataGraphicItem | undefined) => void;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void, run: Run, targets: (page: VisioPage) => string[]);
    open(): void;
    /** Rebuild the list from the drawing, keeping the selected item when it is still there. */
    refresh(): void;
}
export {};
