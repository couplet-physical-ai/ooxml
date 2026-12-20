/**
 * table-style-borders.ts  -  resolve table-style borders for one cell.
 *
 * Issue #71: tables that get their gridlines from the table style
 * (`a:tcStyle/a:tcBdr`) rendered borderless because the band-style helper
 * emitted only backgrounds/text. This module maps the parsed
 * {@link ParsedTableStyleBorders} of the applicable sections onto a cell's
 * four CSS edges, honouring the ECMA-376 §21.1.3.14 part sequence, which is
 * the application order from lowest precedence to highest:
 *
 *   wholeTbl < band1H < band2H < band1V < band2V < lastCol < firstCol
 *           < lastRow < seCell < swCell < firstRow < neCell < nwCell
 *
 * Per-cell explicit `a:lnX` borders are parsed elsewhere (into
 * {@link PptxTableCellStyle}) and applied on top of this lower layer, so they
 * naturally win.
 */
import type { ParsedTableStyleEntry, ParsedTableStyleFill, PptxTableData } from 'ooxml-core/pptx';
import type { DiagonalBorderInfo } from './table-style.js';
/** CSS shorthand for a cell's four edges (any subset may be present). */
export interface CellBorderCss {
    borderTop?: string;
    borderBottom?: string;
    borderLeft?: string;
    borderRight?: string;
}
/** Resolve a scheme-colour style fill to a concrete CSS colour string. */
export type ResolveBorderColor = (fill: ParsedTableStyleFill | undefined) => string | undefined;
/** Coordinates + banding context needed to select the applicable sections. */
export interface CellBorderPosition {
    rowIndex: number;
    cellIndex: number;
    rowCount: number;
    columnCount: number;
}
/**
 * Resolve the CSS borders a cell inherits from its table style. Returns
 * `undefined` when the style defines no applicable borders (so the caller can
 * keep its own fallback border, e.g. the hardcoded total-row line).
 */
export declare function resolveCellBorderCss(entry: ParsedTableStyleEntry | undefined, tableData: PptxTableData, pos: CellBorderPosition, resolve: ResolveBorderColor): CellBorderCss | undefined;
/**
 * Resolve the diagonal borders (`a:tl2br` / `a:tr2bl`) a cell inherits from its
 * table style, honouring the same section precedence as the edge borders. The
 * per-cell explicit diagonals (parsed into the cell style) are applied on top
 * by the caller, so they still win.
 *
 * Returns `undefined` when the applicable sections define no diagonal.
 */
export declare function resolveStyleDiagonalBorders(entry: ParsedTableStyleEntry | undefined, tableData: PptxTableData, pos: CellBorderPosition, resolve: ResolveBorderColor): DiagonalBorderInfo | undefined;
//# sourceMappingURL=table-style-borders.d.ts.map