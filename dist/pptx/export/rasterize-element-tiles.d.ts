import type { RasterizeElementOptions } from './rasterize-element.js';
import type { RasterStrategy } from './rasterize-element-strategy.js';
/** One rasterised tile: its full-raster position/size plus the canvas and strategy that produced it. */
export interface RasterizedTile {
    /** 0-based column index (tiles in the same row share increasing `col`). */
    col: number;
    /** 0-based row index. */
    row: number;
    /** Left edge, in full-raster device pixels. */
    x: number;
    /** Top edge, in full-raster device pixels. */
    y: number;
    width: number;
    height: number;
    canvas: HTMLCanvasElement;
    strategy: RasterStrategy;
}
/** The full set of tiles covering one element's export, tiled or not. */
export interface RasterizeElementTilesResult {
    /** Full raster width in device pixels (sum of every column's width). */
    fullWidth: number;
    /** Full raster height in device pixels (sum of every row's height). */
    fullHeight: number;
    /** `false` when a single tile already covers the whole export. */
    tiled: boolean;
    /** Every tile, row-major order. Exactly one entry when `tiled` is `false`. */
    tiles: RasterizedTile[];
}
/** Prefix of the console warning emitted when a raster strategy silently degrades. */
export declare const RASTER_STRATEGY_FALLBACK_WARNING = "[pptx-viewer] raster export:";
/**
 * Rasterise `element` (an attached, `naturalWidth` x `naturalHeight` CSS-pixel
 * stage) at `options.scale` into its raw per-tile canvases, tiling
 * transparently whenever the requested resolution exceeds the browser's
 * canvas cap. Builds the `foreignObject` SVG body once and reuses it for
 * every tile (see `render/foreign-object-svg-document.ts`).
 */
export declare function rasterizeElementTiles(element: HTMLElement, naturalWidth: number, naturalHeight: number, doc: Document, options: RasterizeElementOptions): Promise<RasterizeElementTilesResult>;
/**
 * Group `tiles` (row-major, as returned by {@link rasterizeElementTiles}) into
 * a 2D array indexed `[row][col]`. Shared by every caller that stitches tiles
 * row-by-row (`rasterize-element.ts`'s PNG stitch, `rasterize-element-tiled-canvas.ts`'s
 * canvas stitch) so the row/col grouping is written once.
 */
export declare function groupTilesByRow(tiles: readonly RasterizedTile[]): RasterizedTile[][];
//# sourceMappingURL=rasterize-element-tiles.d.ts.map