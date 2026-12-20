/**
 * Tile previews for the Chart Design galleries every product shares (Chart Styles, Change Colors,
 * Quick Layout): a small clustered-column chart in the given colours, a palette's swatch strip and
 * a schematic of a Quick Layout's element set. Each tile is one self-contained `<svg>` string.
 *
 * Moved from `src/ui/src/pptx/render/ribbon-galleries/chart-gallery-tiles.ts`.
 *
 * @module chart/gallery-tiles
 */
import type { ChartLayoutSketch } from 'ooxml-core/chart';
export { swatchStripSvg } from '../ribbon/color-preview.js';
export type { ChartLayoutSketch } from 'ooxml-core/chart';
/** A clustered column chart: three categories of `colors.length` (max 4) bars. */
export declare function columnChartTileSvg(colors: readonly string[], size: {
    width: number;
    height: number;
}): string;
/** A schematic of a Quick Layout: title bar, legend box, axis titles, gridlines, labels, table. */
export declare function chartLayoutTileSvg(sketch: ChartLayoutSketch, size: {
    width: number;
    height: number;
}): string;
