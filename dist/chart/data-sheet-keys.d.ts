/**
 * Keyboard behaviour of the chart data sheet, as a pure decision so it is tested without a DOM.
 * It follows the spreadsheet PowerPoint opens for Edit Data:
 *
 * - a focused cell is `ready`: arrows move to the neighbouring cell, typing replaces the text
 *   and enters `enter` mode, F2 enters `edit` mode with the caret at the end;
 * - in `enter` mode arrows commit and move, in `edit` mode they move the caret;
 * - Enter commits and moves down (Shift+Enter up), Tab right (Shift+Tab left); Tab past the last
 *   column and Shift+Tab before the first leave the sheet, as they would leave any field;
 * - Escape restores the cell's text and returns to `ready`.
 *
 * Cells use the grid coordinates of `ooxml-core/chart` `data-sheet`: row 0 is the series names,
 * column 0 the category labels, and the corner cell (0, 0) does not exist.
 */
export type ChartDataSheetMode = 'ready' | 'enter' | 'edit';
export interface ChartDataSheetKey {
    key: string;
    shiftKey?: boolean;
    ctrlKey?: boolean;
    metaKey?: boolean;
    altKey?: boolean;
}
export type ChartDataSheetKeyAction = {
    type: 'move';
    row: number;
    col: number;
} | {
    type: 'edit';
} | {
    type: 'revert';
} | {
    type: 'typing';
} | {
    type: 'native';
};
/** What a key does in a cell at (`row`, `col`) of a sheet `rows` x `cols` (corner included). */
export declare function chartDataSheetKeyAction(key: ChartDataSheetKey, mode: ChartDataSheetMode, row: number, col: number, rows: number, cols: number): ChartDataSheetKeyAction;
