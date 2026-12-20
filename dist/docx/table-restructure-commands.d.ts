import { type GridRect, type IdFactory } from 'ooxml-core/docx/ui';
import type { Table } from 'ooxml-core/docx';
import { Selection } from 'prosemirror-state';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { type Slot } from './table-restructure.js';
import { type Split } from './table-restructure-split.js';
export type { Split } from './table-restructure-split.js';
export type RestructureCommand = 'rowBefore' | 'rowAfter' | 'deleteRow' | 'columnBefore' | 'columnAfter' | 'deleteColumn' | 'mergeCells' | 'splitCell' | 'deleteCellsUp' | 'insertCellsDown' | 'deleteCellsLeft' | 'insertCellsRight';
export declare const isGridCommand: (action: string) => action is RestructureCommand;
export interface RestructureContext {
    table: ProseMirrorNode;
    tablePos: number;
    nested: boolean;
    skeleton: Table;
    /** The cells the selection touches, with their row and position in the row. */
    selected: {
        slot: Slot;
        index: number;
    }[];
    rect: GridRect;
    mergeRect: GridRect;
}
/** The innermost table around the selection, when the structure commands can edit it. */
export declare function restructureContext(view: EditorView, includePlain?: boolean, selection?: Selection): RestructureContext | undefined;
/** Whether the merged-table commands (not the rectangular-table ones) own this table. */
export declare function usesRestructure(ctx: RestructureContext | undefined): boolean;
/** Whether `action` applies to the table around the selection (a dry run of the edit). */
export declare function canRestructure(ctx: RestructureContext, action: RestructureCommand, split?: Split): boolean;
/** The size the Split Cells dialog starts from, or undefined when nothing can be split. */
export declare function splitTarget(view: EditorView): Split | undefined;
/** Applies `action` to the table around the selection; false when it cannot be applied. */
export declare function executeRestructure(view: EditorView, action: RestructureCommand, newId: IdFactory, split?: Split): boolean;
/**
 * Applies a table edit computed from the table around the selection (Distribute Rows and Columns),
 * through the merge-aware writer; false when it cannot be applied.
 */
export declare function restructureWith(view: EditorView, edit: (ctx: RestructureContext) => Table | undefined, newId: IdFactory): boolean;
/** Prepare an edit at explicit cell endpoints without disturbing the live selection. */
export declare function cellEditTransaction(view: EditorView, ctx: RestructureContext, newId: IdFactory, split?: Split): import("prosemirror-state").Transaction | undefined;
