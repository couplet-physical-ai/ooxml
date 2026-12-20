import type { ViewerController, ViewerState } from './controller.js';
import { ViewerDialog } from './viewer-dialog.js';
/**
 * Home > Clipboard > Paste Special: paste the clipboard as Visio shapes (the viewer's own shape
 * clipboard), as unformatted text in a new text box, or as a picture (PNG, JPEG or GIF through
 * the picture insertion edit). Reading the clipboard needs the browser's permission.
 */
export declare class ViewerPasteSpecial {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    private readonly pasteShapes;
    readonly dialog: ViewerDialog;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void, pasteShapes: () => Promise<void>);
    open(): void;
    render(state: ViewerState): void;
}
