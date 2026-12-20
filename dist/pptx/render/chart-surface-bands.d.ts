/**
 * Isometric projection primitive, `c:bandFmts` colour-band resolution, and
 * `c:floor` / `c:sideWall` / `c:backWall` backdrop panels for the surface
 * chart's isometric SVG renderer ({@link ./chart-surface-treemap.ts}).
 *
 * Split out of `chart-surface-treemap.ts` to keep that file's two view-model
 * builders (isometric + flat) readable; everything here is pure geometry/
 * colour resolution with no view-model assembly of its own.
 *
 * @module chart-surface-bands
 */
import type { PptxChart3DSurface, PptxChartBandFmt } from 'ooxml-core/pptx';
import type { SvgPolygon } from './chart-view-model.js';
export declare const ISO_COS30: number;
export declare const ISO_SIN30: number;
/** Project a 3-D (x, y, z) grid coordinate to 2-D isometric screen space. */
export declare function isoProject(x: number, y: number, z: number): {
    screenX: number;
    screenY: number;
};
/**
 * Resolve a surface facet's fill from `c:bandFmts` (discrete colour bands)
 * when authored, falling back to `undefined` so the caller uses the
 * continuous colour ramp instead.
 *
 * PowerPoint assigns bands from the value axis's major-unit intervals; this
 * renderer has no axis-tick model for a surface chart, so `bandFmts` (sorted
 * by `index`) is treated as N equal-width bands across the normalised
 * `[0, 1]` value range, which reproduces the common case (bands evenly
 * spaced end to end) without needing the authored major-unit spacing.
 */
export declare function resolveSurfaceBandFill(t: number, bandFmts: ReadonlyArray<PptxChartBandFmt> | undefined): string | undefined;
/** The three `c:chart`-level 3D surfaces the isometric renderer can paint. */
export interface SurfaceWallSources {
    floor?: PptxChart3DSurface;
    sideWall?: PptxChart3DSurface;
    backWall?: PptxChart3DSurface;
}
/**
 * Build the floor/back-wall/side-wall backdrop panels for the isometric
 * surface renderer, in back-to-front paint order (so the caller can prepend
 * them ahead of the mesh facets). Back wall and side wall meet at the far
 * (row=0, col=0) corner; the floor spans the whole footprint at z=0. Wall
 * height uses the fixed headroom (`zScale`) rather than the data height,
 * matching PowerPoint's static walls. Omits any panel whose surface has no
 * authored fill colour.
 */
export declare function buildSurfaceWallPanels(cols: number, rows: number, cellSize: number, zScale: number, offsetX: number, offsetY: number, surfaces: SurfaceWallSources): SvgPolygon[];
//# sourceMappingURL=chart-surface-bands.d.ts.map