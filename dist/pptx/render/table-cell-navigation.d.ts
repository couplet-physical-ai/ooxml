/**
 * table-cell-navigation.ts: where the caret goes when it leaves a table cell
 * being edited, decided once for every binding.
 *
 * PowerPoint's table text keys: Tab moves to the next cell and selects its
 * text, Shift+Tab to the previous one; Tab in the last cell adds a row and
 * moves into it. An arrow key at the edge of the cell's text moves to the
 * neighbouring cell (Left at the start, Right at the end, Up on the first
 * line, Down on the last). Merged continuation cells are skipped: the move
 * lands on the cell that owns the merge. `left` and `right` are logical
 * (back and forward in reading order); in right-to-left text the arrow keys
 * map onto them mirrored.
 *
 * @module render/table-cell-navigation
 */
import type { PptxTableData } from 'ooxml-core/pptx';
import type { InlineTextFormatProperty } from './editor-keymap-chords.js';
/** A move out of the edited cell. */
export type TableCellNavigationKey = 'next' | 'previous' | 'up' | 'down' | 'left' | 'right';
/** Where the caret lands in the cell it moves to. */
export type TableCellCaret = 'all' | 'start' | 'end';
/** The decision for one move. */
export type TableCellNavigation = {
    kind: 'move';
    row: number;
    col: number;
    caret: TableCellCaret;
}
/** Tab in the last cell: append a row, then edit `(row, col)` of it. */
 | {
    kind: 'append-row';
    row: number;
    col: number;
    caret: 'all';
}
/** At the table's edge: the caret stays where it is. */
 | {
    kind: 'stay';
};
interface CellPos {
    row: number;
    col: number;
}
/** The cell that owns grid position `(row, col)`, walking back over merge continuations. */
export declare function tableCellOwner(data: PptxTableData, row: number, col: number): CellPos | undefined;
/**
 * Resolve a move from the edited cell `from`. `left` and `right` follow the
 * reading order (wrapping between rows) like Shift+Tab and Tab, but put the
 * caret at the end or the start of the cell instead of selecting its text.
 */
export declare function resolveTableCellNavigation(data: PptxTableData | undefined, from: CellPos, key: TableCellNavigationKey): TableCellNavigation;
/** Where the caret is in the cell's text, for the arrow-key boundaries. */
export interface TableCellCaretState {
    /** The selection is a caret (nothing selected). */
    collapsed: boolean;
    atStart: boolean;
    atEnd: boolean;
    onFirstLine: boolean;
    onLastLine: boolean;
    /** The cell's text runs right to left (a right-to-left table or paragraph). */
    rtl?: boolean;
}
/** What a key press in the cell editor does. */
export type TableCellEditorKeyAction = {
    kind: 'navigate';
    key: TableCellNavigationKey;
} | {
    kind: 'exit';
} | {
    kind: 'paragraph';
} | {
    kind: 'line-break';
} | {
    kind: 'tab-character';
} | {
    kind: 'format';
    property: InlineTextFormatProperty;
} | {
    kind: 'suppress';
};
/** The parts of a keyboard event the mapping reads. */
export interface TableCellEditorKeyInput {
    key: string;
    shiftKey: boolean;
    ctrlKey: boolean;
    metaKey: boolean;
    altKey: boolean;
    isComposing?: boolean;
}
/**
 * Map a key press in the cell editor, or `null` to let the browser edit the
 * text as usual. Escape leaves editing with the cell selected; the text typed
 * so far is kept, as in PowerPoint.
 */
export declare function mapTableCellEditorKey(input: TableCellEditorKeyInput, caret: TableCellCaretState): TableCellEditorKeyAction | null;
export {};
//# sourceMappingURL=table-cell-navigation.d.ts.map