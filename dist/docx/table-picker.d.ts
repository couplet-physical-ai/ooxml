/** Word's table size picker: how many columns and rows fit the grid, and the hard limits. */
export declare const PICKER_COLUMNS = 10;
export declare const PICKER_ROWS = 8;
/** Clamps a typed size to what the editor inserts. */
export declare function clampTableSize(value: number, max: number): number;
/**
 * The Insert > Table drop-down: hover a grid to preview "columns x rows" and click to insert, or
 * type a size. Arrow keys move over the grid and Enter inserts, so it works without a mouse.
 */
export declare function openTablePicker(anchor: HTMLElement, onPick: (rows: number, columns: number) => void, onClose: () => void): void;
