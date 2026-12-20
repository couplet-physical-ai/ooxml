import type { Node } from 'prosemirror-model';
import { Mapping } from 'prosemirror-transform';
/**
 * Where an edit changed the document, found by comparing the documents instead of the steps, so
 * typing, undo, paste and remote changes are handled alike. Unchanged nodes are shared, so both
 * cost one pointer comparison per unchanged sibling.
 *
 * A document change that stayed inside one textblock: everything outside the block's content,
 * the block's own type and attributes and every ancestor's included, is unchanged.
 */
export interface TextblockEdit {
    /** The textblock's position, the same in both documents. */
    readonly pos: number;
    readonly before: Node;
    readonly after: Node;
    /** Maps positions of the earlier document onto the later one. */
    readonly map: Mapping;
}
/**
 * The one textblock `after` changed relative to `before`, or `null` when the change reached
 * anything else (another block, a block's attributes, the document's attributes) or nothing
 * changed. Comparing the documents instead of the steps covers typing, undo, paste and remote
 * changes alike; unchanged nodes are shared, so this costs one pointer comparison per sibling.
 */
export declare function textblockEdit(before: Node, after: Node): TextblockEdit | null;
/**
 * A document change confined to a run of top-level blocks: blocks `fromIndex` to
 * `toIndexBefore` (exclusive) of the earlier document became blocks `fromIndex` to
 * `toIndexAfter` of the later one, and every block outside them is unchanged.
 */
export interface BlockRangeEdit {
    /** Where the first changed block starts, the same in both documents. */
    readonly from: number;
    /** Where the changed blocks end in the earlier document. */
    readonly toBefore: number;
    /** Where the changed blocks end in the later document. */
    readonly toAfter: number;
    readonly fromIndex: number;
    readonly toIndexBefore: number;
    readonly toIndexAfter: number;
    /** Maps positions of the earlier document onto the later one, the changed blocks replaced. */
    readonly map: Mapping;
}
/**
 * The top-level blocks `after` replaced relative to `before`: a paragraph split or join, a paste
 * of a few paragraphs, a deleted table, or any of their undos. `null` when nothing changed, the
 * document's own attributes changed, or more than `maxBlocks` blocks changed on either side.
 */
export declare function blockRangeEdit(before: Node, after: Node, maxBlocks?: number): BlockRangeEdit | null;
/**
 * How many top-level blocks an edit may replace for a plugin to redraw only them; past it, one
 * sorted pass over the whole document is as quick as patching the previous decorations.
 */
export declare function incrementalBlockLimit(doc: Node): number;
