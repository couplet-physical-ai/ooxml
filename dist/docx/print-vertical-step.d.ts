import type { PrintEditingIndex } from './print-editing-index.js';
/**
 * The line one step up or down from `line`. Outside tables that is the next rendered line; inside a
 * table it stays in the cell, then moves to the cell of the next row under the same x, and leaves
 * the table past its last or first row. Entering a table lands in the cell under `x`.
 */
export declare function stepVertical(index: PrintEditingIndex, line: HTMLElement, direction: number, x: number): HTMLElement;
