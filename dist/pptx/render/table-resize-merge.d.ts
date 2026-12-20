/**
 * table-resize-merge.ts - which stretches of a table's internal boundaries are
 * real cell edges once merged cells are taken into account.
 *
 * A row boundary inside a vertically merged cell (or a column boundary inside
 * a horizontally merged one) is not a visible edge, and PowerPoint offers no
 * resize there. Drawing a full-width row handle across a `rowspan` cell put a
 * resize target over the middle of that cell, so a click on the merged cell
 * started a row drag instead of selecting it. Every binding's resize overlay
 * uses these helpers to draw handles only along real edges and to ignore a
 * press that lands on a boundary inside a merge.
 *
 * Pure and framework-free. Cells are indexed by grid column, the way the
 * parser stores them (continuation cells are present with `hMerge` / `vMerge`).
 */
import type { PptxTableRow } from 'ooxml-core/pptx';
/** An inclusive run of grid indexes along which a boundary is a real edge. */
export interface TableBoundaryRun {
    start: number;
    end: number;
}
/** A row-boundary handle segment, as percentages of the table width. */
export interface TableRowHandleSegment {
    leftPct: number;
    widthPct: number;
}
/**
 * Where merged cells cross the internal boundaries.
 * `rows[b][c]` is true when a merge spans row boundary `b` (between rows `b`
 * and `b + 1`) at grid column `c`; `columns[b][r]` is true when a merge spans
 * column boundary `b` (between columns `b` and `b + 1`) at row `r`.
 */
export interface TableMergeCrossings {
    rows: boolean[][];
    columns: boolean[][];
}
/** Map every internal boundary to the grid lines a merged cell spans it at. */
export declare function computeTableMergeCrossings(rows: readonly PptxTableRow[], columnCount: number): TableMergeCrossings;
/** The maximal runs of indexes a boundary is NOT crossed at (its real edges). */
export declare function openBoundaryRuns(crossed: readonly boolean[]): TableBoundaryRun[];
/** Row-boundary handle segments for one boundary, positioned by column widths. */
export declare function rowHandleSegments(crossed: readonly boolean[], columnWidths: readonly number[], rtl?: boolean): TableRowHandleSegment[];
/**
 * Column-boundary handle segments for one boundary, in pixels from the table
 * top, given the measured internal row boundaries and the table height.
 */
export declare function columnHandleSegments(crossed: readonly boolean[], rowBounds: readonly number[], tableHeight: number): {
    top: number;
    height: number;
}[];
/** The grid column under a horizontal position given as a fraction (0-1) of the table width. */
export declare function columnIndexAtFraction(columnWidths: readonly number[], fraction: number): number;
/** The row under a vertical offset, given the internal row boundaries in the same units. */
export declare function rowIndexAtOffset(rowBounds: readonly number[], offset: number): number;
/** Whether a press at `xFraction` (0-1 of the width) on row boundary `boundary` falls inside a merge. */
export declare function isRowBoundaryMergedAt(crossings: TableMergeCrossings, boundary: number, columnWidths: readonly number[], xFraction: number, rtl?: boolean): boolean;
/** Whether a press at `offset` (same units as `rowBounds`) on column boundary `boundary` falls inside a merge. */
export declare function isColumnBoundaryMergedAt(crossings: TableMergeCrossings, boundary: number, rowBounds: readonly number[], offset: number): boolean;
//# sourceMappingURL=table-resize-merge.d.ts.map