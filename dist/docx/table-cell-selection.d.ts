import { Slice, type Node, type ResolvedPos } from 'prosemirror-model';
import { Plugin, Selection, SelectionRange, type SelectionBookmark } from 'prosemirror-state';
import type { Mappable } from 'prosemirror-transform';
/** A column is a disjoint selection. Keep each range limited to one cell. */
export declare class TableCellSelection extends Selection {
    visible: boolean;
    constructor(ranges: SelectionRange[], anchor: ResolvedPos, head: ResolvedPos);
    eq(other: Selection): boolean;
    map(doc: Node, mapping: Mappable): Selection;
    getBookmark(): SelectionBookmark;
    content(): Slice;
    toJSON(): {
        type: string;
        ranges: number[][];
    };
    static fromJSON(doc: Node, json: unknown): Selection;
}
export declare function fromRanges(ranges: SelectionRange[], doc: Node): Selection;
export declare function tableCellSelectionPlugin(): Plugin;
