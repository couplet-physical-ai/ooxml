/**
 * table-cell-paragraphs.ts - lay a table cell's text out paragraph by paragraph.
 *
 * Lays out a cell with `PptxTableCell.paragraphs` as one block per paragraph,
 * using the CSS shape text uses. Bindings map these blocks onto their own
 * markup.
 *
 * @module render/table-cell-paragraphs
 */
import type { PptxTableCell } from 'ooxml-core/pptx';
import type { FontBoxMeasure } from './paragraph-baseline.js';
import type { CellTextRun, TableCellCss } from './table-style.js';
/** One paragraph of a cell: its block CSS and the runs inside it. */
export interface CellParagraphBlock {
    css: TableCellCss;
    runs: CellTextRun[];
}
/** What a caller can tell {@link cellParagraphBlocks} about the cell it paints. */
export interface CellBlockOptions {
    cellCss?: TableCellCss | undefined;
    defaultFontPt?: number | undefined;
    measure?: FontBoxMeasure | undefined;
}
/**
 * Resolve a cell's paragraphs into blocks.
 *
 * A cell edited to plain text has no runs; its text is then one run in its
 * one remaining paragraph.
 *
 * @param cell - The cell being painted.
 * @param options - `cellCss`, the cell's resolved style (its font and line
 *   height, which a paragraph without its own inherits), and `defaultFontPt`,
 *   the table's default text size: with them a paragraph is moved onto
 *   PowerPoint's baselines (see `table-cell-baseline`). `measure` replaces the
 *   canvas font measurement in tests.
 * @returns One block per paragraph, or `undefined` when the cell has no
 *   paragraph layout or nothing in it needs blocks, in which case the binding
 *   draws its runs as before.
 */
export declare function cellParagraphBlocks(cell: PptxTableCell, options?: CellBlockOptions): CellParagraphBlock[] | undefined;
//# sourceMappingURL=table-cell-paragraphs.d.ts.map