/**
 * table-tsv-paste.ts: pasting tab-separated plain text (cells copied from a
 * spreadsheet, or typed with tabs) into a table. The text is split into a
 * grid and written from the anchor cell, one value per cell, adding rows
 * and columns when the grid runs past the table's edge.
 *
 * @module render/table-tsv-paste
 */
import type { PptxTableData } from 'ooxml-core/pptx';
import type { TableGridFill } from 'ooxml-core/pptx/editor/render/table-grid-fill';
/**
 * Split clipboard text into rows of cell values: rows on line breaks (CRLF,
 * CR or LF), values on tabs. A value in double quotes may hold tabs, line
 * breaks and doubled quotes, as spreadsheets write them. One trailing line
 * break (spreadsheets end every copied row with one) adds no row.
 */
export declare function parseTabularText(text: string): string[][];
/**
 * Whether pasted text should fill cells rather than go into the edited cell
 * as text: it holds a tab, or several lines that end with a line break (a
 * column of spreadsheet cells). Plain multi-line text without either stays
 * in one cell as paragraphs, as PowerPoint pastes it.
 */
export declare function isTabularPaste(text: string): boolean;
/** A cell position in grid coordinates. */
export interface TablePasteAnchor {
    row: number;
    col: number;
}
/**
 * Plan a grid paste at `anchor`: how many rows and columns the table must
 * grow by, and which value goes into which cell. Positions inside a merged
 * cell are left out, so a merge keeps the value written to its owner.
 */
export declare function planTableGridPaste(data: PptxTableData, anchor: TablePasteAnchor, grid: readonly (readonly string[])[]): TableGridFill;
//# sourceMappingURL=table-tsv-paste.d.ts.map