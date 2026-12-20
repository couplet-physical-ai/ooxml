import { type GridRect, type IdFactory } from 'ooxml-core/docx/ui';
import type { Table } from 'ooxml-core/docx';
export interface Split {
    rows: number;
    columns: number;
    /** Split Cells on several cells: merge them first (Word's default) or split each one. */
    merge?: boolean;
    /** Writer keeps a cell's paragraphs together even across a column split. */
    keepParagraphsInFirstCell?: boolean;
}
/** What the split needs to know of the selection: the table and the cells it touches. */
export interface SplitSelection {
    skeleton: Table;
    /** Each selected cell by its row and index in the row. */
    cells: readonly {
        row: number;
        index: number;
    }[];
    mergeRect: GridRect;
}
/** The table after the split, or undefined when Word would refuse it. */
export declare function splitSelection(selection: SplitSelection, size: Split, newId: IdFactory): Table | undefined;
/** The size the Split Cells dialog starts from, or undefined when nothing can be split. */
export declare function splitDimensions(selection: SplitSelection): Split | undefined;
