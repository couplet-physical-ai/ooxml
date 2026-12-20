/**
 * The Table Styles gallery tile: a 5 x 5 mini table painted through the SAME
 * resolver the slide renderer uses (`getTableCellBandStyle`), so a tile shows
 * exactly what a pick will render. Like PowerPoint's gallery, it follows the
 * selected table's Table Style Options (header row, banded rows, first
 * column, ...); without a table it shows PowerPoint's new-table defaults.
 *
 * @module render/ribbon-galleries/table-style-tile-svg
 */
import type { PptxTableData, PptxThemeColorScheme, PptxThemeFormatScheme } from 'ooxml-core/pptx';
/** The Table Style Options a tile previews: the `a:tblPr` emphasis flags. */
export type TableStyleTileOptions = Pick<PptxTableData, 'firstRowHeader' | 'lastRow' | 'firstCol' | 'lastCol' | 'bandedRows' | 'bandedColumns'>;
/** The options of `tableData`, for a tile that previews a pick on it. */
export declare function tableStyleTileOptions(tableData: PptxTableData): TableStyleTileOptions;
/**
 * A CSS border -> a stroke, or null for `none` / an unknown value. The
 * resolver writes widths through `screenBorder`, so a border reads
 * `max(1px, var(--...)) solid #FFFFFF`; a plain `1px solid #FFFFFF` is read too.
 */
export declare function tileBorderStroke(value: string | number | undefined): {
    width: number;
    color: string;
} | null;
/**
 * The mini-table tile for built-in style `styleId` under `colorScheme` and
 * `options`, with the theme's `formatScheme` for the styles that draw through
 * theme fill and line references ("Themed Style 1/2").
 */
export declare function tableStyleTileSvg(styleId: string, colorScheme: PptxThemeColorScheme, size: {
    width: number;
    height: number;
}, options?: TableStyleTileOptions, formatScheme?: PptxThemeFormatScheme): string;
//# sourceMappingURL=table-style-tile-svg.d.ts.map