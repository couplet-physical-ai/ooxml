/**
 * Table Layout > Rows & Columns, Merge, Cell Size and Alignment as pure table edits: each takes
 * the table element and the selected cells and returns the element patch the binding applies
 * through its normal update + history path, or `null` when the edit does not apply.
 *
 * Structure edits go through the element-level helpers so `rawXml` stays in step with
 * `tableData` (the renderers and the save writer read it in preference). Size, merge and cell
 * style edits patch `tableData` only, as the Inspector's table panel does.
 *
 * @module render/ribbon-galleries/table-layout-ops
 */
import type { PptxTableCellStyle, PptxTableData, TablePptxElement } from 'ooxml-core/pptx';
import type { RibbonGalleryApplyResult } from './gallery-types.js';
/** A selected cell, as every binding tracks it. */
export interface TableLayoutCell {
    row: number;
    column: number;
}
export interface TableSelectionBounds {
    minRow: number;
    maxRow: number;
    minColumn: number;
    maxColumn: number;
}
/** The cursor / range state React, Vue and Angular keep for the table under edit. */
export interface TableCursorState {
    rowIndex: number;
    columnIndex: number;
    selectedCells?: ReadonlyArray<{
        row: number;
        col: number;
    }> | undefined;
}
/**
 * The cells a Table Layout command acts on: the selected range, else the cell under the cursor,
 * else none (the table frame is selected).
 */
export declare function tableLayoutCells(state: TableCursorState | null | undefined): TableLayoutCell[];
export declare function selectionBounds(cells: readonly TableLayoutCell[]): TableSelectionBounds | null;
export type InsertSide = 'above' | 'below' | 'left' | 'right';
/**
 * Insert a row or column next to the selection. With no selection the table's edge is used
 * (above/left: before the first, below/right: after the last).
 */
export declare function insertNextToSelection(element: TablePptxElement, cells: readonly TableLayoutCell[], side: InsertSide): RibbonGalleryApplyResult | null;
/** Delete every row (or column) the selection touches; the last one is never removed. */
export declare function deleteSelected(element: TablePptxElement, cells: readonly TableLayoutCell[], axis: 'row' | 'column'): RibbonGalleryApplyResult | null;
/** True when the selection is a mergeable rectangle of two or more cells. */
export declare function canMergeSelection(data: PptxTableData, cells: readonly TableLayoutCell[]): boolean;
/** True when the selection holds the anchor of a merged cell. */
export declare function canSplitSelection(data: PptxTableData, cells: readonly TableLayoutCell[]): boolean;
export declare function mergeSelection(element: TablePptxElement, cells: readonly TableLayoutCell[]): RibbonGalleryApplyResult | null;
export declare function splitSelection(element: TablePptxElement, cells: readonly TableLayoutCell[]): RibbonGalleryApplyResult | null;
/**
 * Distribute rows or columns evenly. Two or more selected rows (columns) are evened among
 * themselves; otherwise the whole table is, as PowerPoint does.
 */
export declare function distribute(element: TablePptxElement, cells: readonly TableLayoutCell[], axis: 'row' | 'column'): RibbonGalleryApplyResult | null;
/**
 * Apply `patch` (and drop the `clear` keys) on the selected cells, or on every cell when the
 * table frame itself is selected (no cells).
 */
export declare function styleCells(element: TablePptxElement, cells: readonly TableLayoutCell[], patch: Partial<PptxTableCellStyle>, clear?: ReadonlyArray<keyof PptxTableCellStyle>): RibbonGalleryApplyResult | null;
/**
 * Restyle cells one by one: `restyle` returns a cell's new style, or `undefined` to leave the
 * cell as it is. For edits whose patch depends on where the cell sits, such as borders.
 */
export declare function mapCellStyles(element: TablePptxElement, restyle: (row: number, column: number, style: PptxTableCellStyle | undefined) => PptxTableCellStyle | undefined): RibbonGalleryApplyResult | null;
//# sourceMappingURL=table-layout-ops.d.ts.map