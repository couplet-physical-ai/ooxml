import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core.js';
import { type LocalizationKey } from './localization.js';
import { type CellSide } from './table-border-commands.js';
export type FreeformMode = 'draw' | 'erase';
/** A table cell located in the document. */
export interface CellTarget {
    table: ProseMirrorNode;
    tablePos: number;
    nested: boolean;
    /** The cell in the core skeleton: its row and position in that row. */
    row: number;
    index: number;
    /** The cell's position in the table node (its row node and index), for border edits. */
    nodeRow: number;
    nodeColumn: number;
}
/** The table cell around document position `inside`. */
export declare function cellTarget(doc: ProseMirrorNode, inside: number): CellTarget | undefined;
/**
 * Draws a line across a cell: `fraction` of the way across it (a vertical line) or down it (a
 * horizontal one), in logical order. False when the line cannot split the cell there.
 */
export declare function drawLineInCell(view: EditorView, target: CellTarget, orientation: 'vertical' | 'horizontal', fraction: number, defaultWidthTwips?: number): boolean;
/**
 * Erases a side of a cell: merges the two cells beside an inner line, or removes the border of an
 * outer one (in a table without merged cells). Returns the reason when nothing changed.
 */
export declare function eraseCellSide(view: EditorView, target: CellTarget, side: CellSide, fraction?: number): LocalizationKey | undefined;
/** Inserts the one-cell table a drawn rectangle makes at `pos`; false when it is too small. */
export declare function insertDrawnTable(view: EditorView, pos: number, widthTwips: number, heightTwips: number): boolean;
/** Attaches the Draw Table or Eraser pointer tool to the canvas until `signal` aborts. */
export declare function startFreeformTable(core: EditorCore, canvas: HTMLElement, mode: FreeformMode, signal: AbortSignal): void;
