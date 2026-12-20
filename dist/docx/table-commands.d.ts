import type { EditorView } from 'prosemirror-view';
import { type Split } from './table-restructure-commands.js';
export type TableCommand = 'rowBefore' | 'rowAfter' | 'deleteRow' | 'columnBefore' | 'columnAfter' | 'deleteColumn' | 'mergeCells' | 'splitCell' | 'deleteCellsUp' | 'insertCellsDown' | 'deleteCellsLeft' | 'insertCellsRight' | 'deleteTable';
export declare function tableCommandUnavailableReason(action: TableCommand): "tableTab.insertColumnLeft" | "tableTab.mergeSelection" | undefined;
export declare function paragraphIdFactory(view: EditorView): () => string;
/** Reports whether the current selection can receive the requested table edit. */
export declare function canExecuteTableCommand(view: EditorView, action: TableCommand, split?: Split): boolean;
/**
 * Applies a structural command to the table containing the selection: rows and columns of a
 * rectangular table directly, merged and nested tables, and merge and split, through the
 * merge-aware editor. `split` sizes Split Cells (it defaults to two columns).
 */
export declare function executeTableCommand(view: EditorView, action: TableCommand, split?: Split): boolean;
