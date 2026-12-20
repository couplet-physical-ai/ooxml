/**
 * A table style's own background (`a:tblBg`) is one surface under the whole
 * table: a gradient on it runs once from the top edge to the bottom edge, not
 * once per cell. Cells are painted individually here, so each cell that still
 * shows the table background gradient gets a `background-size` and
 * `background-position` that map its box onto its slice of the table.
 */
import type { PptxTableData } from 'ooxml-core/pptx';
import type { TableCellCss } from './table-style.js';
/** Fractions of the table's width and height covered by the cell, and its offset. */
export interface TableCellSlice {
    left: number;
    top: number;
    width: number;
    height: number;
}
/** Locate a cell inside the table as fractions of the table's size. */
export declare function tableCellSlice(tableData: PptxTableData, rowIndex: number, cellIndex: number): TableCellSlice | undefined;
/**
 * Make the table-background gradient `tableBackgroundCss` span the whole table
 * instead of restarting in each cell. A no-op unless the cell's final
 * `background` still ends with that gradient (a translucent band tint is
 * layered on top of it; an opaque fill replaced it).
 */
export declare function spanTableBackground(css: TableCellCss, tableBackgroundCss: string | undefined, tableData: PptxTableData, rowIndex: number, cellIndex: number): void;
//# sourceMappingURL=table-style-bg-span.d.ts.map