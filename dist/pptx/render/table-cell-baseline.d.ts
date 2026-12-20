/**
 * Puts a table cell's paragraph on PowerPoint's baselines.
 *
 * A cell lays its text out with the same line model as a text box (measured
 * on PowerPoint 16 exports: a table cell and a text box with the same font,
 * size and `a:lnSpc` put their baselines on the same pixel for 12 to 40pt
 * text at 50% to 300% and at 6 to 72pt exact), so the move
 * `paragraph-baseline` computes for shape text applies unchanged. Without it
 * the browser centres the leading above and below the line, which put a 150%
 * paragraph 3px high and a 72pt exact one 18px high.
 *
 * @module render/table-cell-baseline
 */
import { type BaselinePlacement, type FontBoxMeasure } from './paragraph-baseline.js';
import { type CellTextRun, type TableCellCss } from './table-style.js';
/** What {@link cellBaselinePlacement} reads from one paragraph block of a cell. */
export interface CellBaselineInput {
    /** The block's runs. */
    runs: readonly CellTextRun[];
    /** The block's own `line-height` (a multiplier or a px string), else the cell's applies. */
    lineHeight: number | string | undefined;
    /** The block's own font size (pt), set when every run sets one. */
    strutPt: number | undefined;
    /** The cell's resolved style: its font and line height for runs and blocks that set none. */
    cellCss: TableCellCss | undefined;
    /** The table's default text size (pt), for a cell that sets none. */
    defaultFontPt?: number | undefined;
    measure?: FontBoxMeasure | undefined;
}
/**
 * The inline style that moves a cell paragraph onto PowerPoint's baselines,
 * or `undefined` when it needs none or cannot be modelled (no known font
 * size, several faces, several sizes other than at a roomy exact pitch,
 * super- and subscripts).
 */
export declare function cellBaselinePlacement(input: CellBaselineInput): BaselinePlacement | undefined;
//# sourceMappingURL=table-cell-baseline.d.ts.map