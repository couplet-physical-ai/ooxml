import type { Table } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
/** One position of a row: a cell node, or a cell the vertical merge above it continues through. */
export interface Slot {
    row: number;
    col: number;
    span: number;
    /** The cell node (the merge start, for a continuation). */
    cell: ProseMirrorNode;
    /** 0 for the cell itself, k for its k-th continuation row. */
    offset: number;
    /** First paragraph id of the source cell this slot stands for. */
    key: string;
}
export declare const keysOf: (cell: ProseMirrorNode) => string[];
export declare const gridOf: (table: ProseMirrorNode) => number[] | undefined;
/** The slots of each row of a table node, left to right. */
export declare function slotsOf(table: ProseMirrorNode): Slot[][];
/** The core model of a table node: cell ids, spans, merges, widths and the formatting new cells copy. */
export declare function skeletonOf(table: ProseMirrorNode): Table;
/** A table node for `result`, a structure edit of `old`'s skeleton; surviving cells keep their content. */
export declare function nodeFromResult(old: ProseMirrorNode, result: Table, nested: boolean): ProseMirrorNode | undefined;
