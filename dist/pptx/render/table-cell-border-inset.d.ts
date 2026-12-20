/**
 * table-cell-border-inset.ts: PowerPoint measures a cell margin from the grid
 * line, so a row is `content + marT + marB` tall whatever the borders are.
 * `border-collapse` puts half of each border inside the cell box, which would
 * add the full border width (about 1px per row for a hairline grid) to every
 * row. This takes that half out of the padding, using the borders the cell
 * finally paints (its own and the ones its table style gives it), for the
 * default margins as well as explicit ones.
 *
 * @module table-cell-border-inset
 */
import type { PptxTableCellStyle } from 'ooxml-core/pptx';
import type { TableCellCss } from './table-style.js';
/** The width in px a resolved `border-*` value paints, 0 for none. */
export declare function borderCssWidthPx(value: unknown): number;
/**
 * Set each side's padding to its margin (the cell's own, else the default
 * already in `css`) less half of the border painted on that side.
 */
export declare function insetPaddingForBorders(css: TableCellCss, cellStyle: PptxTableCellStyle | undefined): void;
//# sourceMappingURL=table-cell-border-inset.d.ts.map