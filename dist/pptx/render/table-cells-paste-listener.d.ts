/**
 * table-cells-paste-listener.ts: the paste entry point for a table with cells
 * selected and no cell being edited. It listens for the document's `paste`
 * event (which the browser fires on Ctrl/Cmd+V when the editor's own keymap
 * leaves the chord to it) in the capture phase, and takes the event only when
 * the binding reports a selected table cell range and the clipboard holds
 * plain text. Everything else (a text box being edited, a cell editor, which
 * handles its own paste, or no table selection) is left to the other paste
 * handlers.
 *
 * @module render/table-cells-paste-listener
 */
import type { TablePptxElement } from 'ooxml-core/pptx';
/** The selected table and cells a paste would fill, or `undefined`. */
export interface TableCellsPasteTarget {
    element: TablePptxElement;
    cells: ReadonlyArray<{
        row: number;
        col: number;
    }>;
}
/**
 * Listen for pastes into a selected cell range. `target` is read at paste
 * time; `apply` receives the updated element. Returns the detach function.
 */
export declare function attachTableCellsPaste(doc: Document, target: () => TableCellsPasteTarget | undefined, apply: (element: TablePptxElement) => void): () => void;
//# sourceMappingURL=table-cells-paste-listener.d.ts.map