/**
 * Background wall/floor panels for the 3D bar/line/area oblique-depth pass.
 *
 * `c:floor`, `c:sideWall`, and `c:backWall` (CT_Surface) are parsed onto
 * `PptxChartData.floor` / `.sideWall` / `.backWall` but, until this module,
 * never painted: a 3D cartesian chart authored with coloured walls rendered
 * with no walls at all. Each panel is a flat quadrilateral swept from the
 * plot's front bounding box to its back bounding box by the same oblique
 * depth vector ({@link ../chart-3d-depth.ts}) that offsets bar/line/area
 * extrusion, so the walls sit in the same illusion of depth as the marks
 * they frame.
 *
 * Deliberately additive and silent: a chart with no authored fill on a given
 * surface renders no panel for it, so an untouched chart's appearance is
 * unchanged. Only cartesian 3D kinds (bar3D/line3D/area3D) call this; pie3D
 * has no plot rectangle to wall in, matching PowerPoint's own behaviour.
 *
 * @module chart-3d-surfaces
 */
import type { PptxChart3DSurface } from 'ooxml-core/pptx';
import type { DepthVector } from './chart-3d-depth.js';
import type { SvgPolygon, SvgPrimitive } from './chart-view-model.js';
import type { SurfaceWallColors } from './surface-chart-3d-walls.js';
/** The three `c:chart`-level 3D surfaces this module can paint. */
export interface Chart3DSurfaces {
    floor?: PptxChart3DSurface;
    sideWall?: PptxChart3DSurface;
    backWall?: PptxChart3DSurface;
}
/**
 * Resolve `c:floor`/`c:sideWall`/`c:backWall` fill colours into the shape the
 * WebGL scenes' wall-panel builder ({@link ../surface-chart-3d-walls.ts},
 * `buildSurfaceWallMeshes`) needs, or `undefined` when none of the three is
 * authored. Single parsing/resolution point for BOTH the flat oblique-depth
 * 2D wall panels ({@link build3DSurfacePanels}) and every interactive WebGL
 * chart scene (surface, bar3D, and future line3D/area3D), so a chart's walls
 * read identically across every presentation instead of each caller
 * re-reading `chartData.floor?.spPr?.fillColor` its own way.
 */
export declare function resolveChart3DWallColors(surfaces: Chart3DSurfaces): SurfaceWallColors | undefined;
interface Bounds {
    minX: number;
    maxX: number;
    minY: number;
    maxY: number;
}
/** Bounding box of the primitive kinds that carry plottable geometry (rect, polygon, polyline). */
export declare function primitivesBounds(prims: readonly SvgPrimitive[]): Bounds | undefined;
/**
 * Build the floor/back-wall/side-wall background panels, furthest-back first
 * so callers can prepend them ahead of the per-mark extrusion. Returns an
 * empty array when none of the three surfaces has an authored fill colour,
 * or when there is no plottable geometry to frame.
 */
export declare function build3DSurfacePanels(prims: readonly SvgPrimitive[], surfaces: Chart3DSurfaces, depth: DepthVector): SvgPolygon[];
export {};
//# sourceMappingURL=chart-3d-surfaces.d.ts.map