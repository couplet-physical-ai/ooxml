/**
 * table-style-cell3d.ts - resolve the `a:tcStyle/a:cell3D` bevel a cell
 * inherits from its table style (CT_TableStyleCellStyle, ECMA-376
 * §21.1.3.14), distinct from the already-supported per-cell
 * `a:tcPr/a:cell3D` on {@link PptxTableCellStyle}.
 *
 * Kept in its own module rather than folded into `table-style.ts` (already
 * well over this repo's 300-line file budget) so this addition doesn't grow
 * that file further (issue G5). Mirrors the exact section precedence
 * `getTableCellBandStyle` in `table-style.ts` applies to fills: wholeTbl <
 * band1H < band2H < band1V < band2V < lastCol < firstCol < lastRow < seCell
 * < swCell < firstRow < neCell < nwCell (last-wins).
 *
 * None of PowerPoint's 74 built-in gallery styles use a style-level bevel (0
 * hits in the built-in catalogue), so this only matters for a hand-authored
 * or third-party table style; it degrades gracefully to "no bevel" otherwise.
 */
import type { ParsedTableStyleEntry, PptxTableCell3D, PptxTableData } from 'ooxml-core/pptx';
import type { CellBorderPosition } from './table-style-borders.js';
/**
 * Resolve the highest-precedence `a:tcStyle/a:cell3D` that applies to a cell
 * at `pos`, or `undefined` when no applicable section defines one.
 */
export declare function resolveTableStyleCell3D(entry: ParsedTableStyleEntry | undefined, tableData: PptxTableData, pos: CellBorderPosition): PptxTableCell3D | undefined;
//# sourceMappingURL=table-style-cell3d.d.ts.map