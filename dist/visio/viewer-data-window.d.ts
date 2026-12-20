import type { VisioDataRecordset } from 'ooxml-core/visio';
/** Drag payload of External Data rows: `{ recordsetId, rowIds }` as JSON. */
export declare const DATA_ROW_MIME = "application/x-visio-viewer-data-row";
export type DataWindowAction = 'link' | 'auto-link' | 'unlink' | 'refresh' | 'remove' | 'close';
/**
 * Visio's External Data window: a grid of the drawing's saved recordsets, docked under the
 * drawing in the shared `office-ui-task-pane` (title and close button), with the recordset
 * picker and the link commands in a bar above the grid.
 */
export declare function createExternalDataWindow(doc: Document): HTMLElement;
export interface DataWindowView {
    recordsets: readonly VisioDataRecordset[];
    active: VisioDataRecordset | undefined;
    selectedRows: ReadonlySet<string>;
    /** Rows linked to the selected shapes, highlighted like Visio's linked-row marker. */
    currentRows: ReadonlySet<string>;
    editable: boolean;
    shapesSelected: boolean;
}
/** Sync the pane with the drawing; the grid is rebuilt only when the recordset changes. */
export declare function renderExternalDataWindow(pane: HTMLElement, view: DataWindowView): void;
