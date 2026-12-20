import type { ViewerController, ViewerState } from './controller.js';
import type { VisioInsertItem } from './ribbon-action.js';
import { InsertDialog } from './viewer-insert-dialog.js';
import type { ChartEditMode } from './viewer-chart-editor.js';
type Run = (action: () => Promise<void>, success: string) => void;
/**
 * Insert-tab Pictures, Link and ScreenTip, plus Ctrl+click link following. Pictures are read
 * from a local file only; links open in a new tab with noopener and never navigate the app.
 */
export declare class ViewerInsert {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    private readonly run;
    private readonly locale;
    readonly input: HTMLInputElement;
    readonly link: InsertDialog;
    readonly tip: InsertDialog;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void, run: Run, locale?: () => string);
    /**
     * Open the embedded OLE object `shapeId` on this page (Visio's double-click on an object):
     * see {@link openOleObject}. Opening only reads the drawing, so a read-only drawing opens it
     * too. False if the shape is not one.
     */
    openObject(shapeId: string): boolean;
    open(item: VisioInsertItem): void;
    close(): void;
    /**
     * Open an editor for the embedded chart `shapeId` on this page: the chart dialog (type, title
     * and data grid, as a double-click does), Edit Data or Format Chart. False if it is not one.
     */
    editChart(shapeId: string, mode?: 'chart' | ChartEditMode): boolean;
    /** Ctrl+click follows a shape's link like Visio; Shift keeps additive selection. */
    wire(viewport: HTMLElement): () => void;
    render(state: ViewerState): void;
}
export {};
