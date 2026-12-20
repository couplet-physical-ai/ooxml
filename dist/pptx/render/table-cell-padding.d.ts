/**
 * table-cell-padding.ts: CSS padding for a table cell's margins. PowerPoint
 * measures a margin from the grid line, so the half of each border that
 * `border-collapse` puts inside the cell is taken out of the padding.
 *
 * @module table-cell-padding
 */
import type { PptxTableCellStyle } from 'ooxml-core/pptx';
import type { TableCellCss } from './table-style.js';
/**
 * Padding for the margins a cell sets. `!== undefined` rather than a truthy
 * check so an explicitly zeroed margin (`<a:marL w="0"/>`, common in dense or
 * image-filled tables) still renders as `0px` instead of falling through to
 * the browser's default cell padding.
 */
export declare function cellPaddingCss(style: PptxTableCellStyle): TableCellCss;
//# sourceMappingURL=table-cell-padding.d.ts.map