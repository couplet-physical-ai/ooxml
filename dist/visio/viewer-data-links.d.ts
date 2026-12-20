import type { ViewerController, ViewerState } from './controller.js';
import { InsertDialog } from './viewer-insert-dialog.js';
type Run = (action: () => Promise<void>, success: string) => void;
/**
 * The External Data window and its links: drag rows onto shapes, link selected rows to selected
 * shapes, link automatically by a key column, unlink and remove recordsets.
 */
export declare class ViewerDataLinks {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    private readonly run;
    readonly pane: HTMLElement;
    readonly autoLink: InsertDialog;
    /** Refresh All, supplied by the Data tab. */
    onRefresh: () => void;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void, run: Run);
    get activeId(): string | undefined;
    toggle(): void;
    show(id?: string): void;
    selectRecordset(id: string | undefined, reveal: boolean): void;
    wire(viewport: HTMLElement): () => void;
    render(state: ViewerState): void;
}
export {};
