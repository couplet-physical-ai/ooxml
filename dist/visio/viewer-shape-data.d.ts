import type { ViewerController, ViewerState } from './controller.js';
import { InsertDialog } from './viewer-insert-dialog.js';
/**
 * Visio's Define Shape Data dialog: add, change and delete the selected shape's Shape Data rows
 * (label, type, format, value, prompt, hidden). Each change is one undoable core edit.
 */
export declare class ViewerShapeData {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    readonly form: InsertDialog;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void);
    open(): void;
    render(state: ViewerState): void;
}
