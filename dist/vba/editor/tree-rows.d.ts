/**
 * The Project Explorer's rows as data: which rows show (children of closed rows left out), their
 * level and place among their siblings, and which of them to draw for a scroll position. Linear in
 * the number of rows. DOM-free.
 *
 * @module vba/editor/tree-rows
 */
import type { VbaEditorModule, VbaEditorProject } from '../types.js';
export declare const ROOT = "project";
export interface Row {
    id: string;
    parent: string | null;
    expandable: boolean;
    module?: VbaEditorModule;
}
export interface PlacedRow {
    row: Row;
    level: number;
    size: number;
    position: number;
}
/** The rows a keyboard walk visits, in order. */
export declare function treeRows(project: VbaEditorProject | null, collapsed: ReadonlySet<string>): Row[];
/** Each row with its level and place among its siblings (the tree is flat in the DOM). */
export declare function placeRows(rows: readonly Row[]): PlacedRow[];
/** Below this many rows every row is drawn. */
export declare const VIRTUAL_ROWS = 300;
/** The rows to draw (`from` to `to`, exclusive) for a scroll position. */
export declare function treeWindow(scrollTop: number, height: number, rowHeight: number, count: number): {
    from: number;
    to: number;
};
