/**
 * table-cell-edit-outcome.ts: what happens to the document and the selection
 * when a table cell editor closes, decided once for every binding.
 *
 * A binding hands the editor's `TableCellEditEnd` here and maps the result:
 * replace the element with `element` (one history entry) when it is set,
 * then edit `edit` (Tab, Shift+Tab, an arrow at the text's edge), select
 * `select` without editing (Escape, a grid paste), or simply stop editing
 * (blur).
 *
 * @module render/table-cell-edit-outcome
 */
import type { PptxTableCell, TablePptxElement, TextSegment } from 'ooxml-core/pptx';
import type { TableCellCaret } from './table-cell-navigation.js';
import type { TableCellEditEnd } from './table-cell-text-editor.js';
export interface TableCellEditOutcome {
    /** The updated element, when the document changed. */
    element?: TablePptxElement;
    /** The cell to edit next, with where its caret starts. */
    edit?: {
        row: number;
        col: number;
        caret: TableCellCaret;
    };
    /** The cell to leave selected (not editing). */
    select?: {
        row: number;
        col: number;
    };
}
export interface TableCellEditOptions {
    /**
     * The host's committed-text transform (Options > Proofing > AutoCorrect),
     * given the edited text and the cell's previous text. Its changes are
     * carried onto the runs like any other edit.
     */
    transformText?: (text: string, previous?: string) => string;
}
/**
 * Resolve the end of an edit of cell `(row, col)` of `element`.
 */
export declare function resolveTableCellEditEnd(element: TablePptxElement, row: number, col: number, end: TableCellEditEnd, options?: TableCellEditOptions): TableCellEditOutcome;
/**
 * A cell's content as the editor opens it (shared so every binding seeds it
 * alike). Given the table element and the cell's position, each run keeps the
 * markup it was read from, so saving the edit loses none of it.
 */
export declare function tableCellEditorSegments(cell: PptxTableCell | undefined, element?: TablePptxElement, row?: number, col?: number): TextSegment[];
/**
 * Paste clipboard text into a table with a cell (or a range of cells)
 * selected and no cell being edited: tab-separated text fills cells from the
 * selection's top-left cell, plain text goes into that cell. Returns the
 * updated element, or `undefined` when there is nothing to paste.
 */
export declare function resolveTableCellsPaste(element: TablePptxElement, cells: ReadonlyArray<{
    row: number;
    col: number;
}>, text: string): TablePptxElement | undefined;
//# sourceMappingURL=table-cell-edit-outcome.d.ts.map