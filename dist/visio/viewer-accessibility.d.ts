import type { ViewerController, ViewerState } from './controller.js';
import { InsertDialog } from './viewer-insert-dialog.js';
/** Review accessibility tools, using native ShapeSheet metadata and the normal edit history. */
export declare class ViewerAccessibility {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    readonly alt: InsertDialog;
    readonly report: InsertDialog;
    readonly results: HTMLElement;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (text: string) => void);
    edit(pageOnly?: boolean): void;
    check(): void;
    close(): void;
    render(state: ViewerState): void;
}
