/**
 * The 3-D Surface chart (`c:surface3DChart`, and `c:surfaceChart` under the
 * 3D opt-in) on the perspective box (`chart-3d-persp-layout.ts`), as pure
 * geometry: PowerPoint colours a surface by VALUE BAND, one band per major
 * unit of the value axis (`gt/chart-16,17`: bands 0-0.5, 0.5-1, ... each in
 * its own colour, listed in the legend in place of the series).
 *
 * - The surface is a grid over categories (x) and series (z), series 1 on the
 *   front edge and the last on the back wall. Each grid cell is split into two
 *   triangles and each triangle clipped into the bands it crosses.
 * - Band colours come from `c:bandFmts` (fill, or the line colour of a
 *   wireframe), else the chart palette cycle PowerPoint uses (accents 1-6,
 *   then the same at 60% luminance).
 * - `c:wireframe` draws, for every band, the grid of the surface clamped
 *   into that band in the band's colour (so a band the surface rises through
 *   shows as a flat grid at its top edge), instead of fills.
 *
 * @module chart-3d-persp-surface
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { PerspChartLayout } from './chart-3d-persp-layout.js';
type Vec3 = [number, number, number];
export interface SurfaceBand {
    /** Legend text, e.g. `0-0.5`. */
    label: string;
    color: string;
}
export interface SurfaceGeometry {
    bands: SurfaceBand[];
    /** Filled triangles as box-space vertex triples, with each triangle's band. */
    triangles: Array<{
        points: [Vec3, Vec3, Vec3];
        band: number;
    }>;
    /** Wireframe segments with each piece's band. */
    segments: Array<{
        from: Vec3;
        to: Vec3;
        band: number;
    }>;
}
type LayoutCore = Pick<PerspChartLayout, 'view' | 'range' | 'valueScale' | 'categoryX'>;
/** Box z of series row `s` of `n` (front edge to back wall). */
export declare function surfaceRowZ(layout: Pick<LayoutCore, 'view'>, s: number, n: number): number;
/** Colours and legend labels for each band. */
export declare function surfaceBands(chartData: PptxChartData, range: LayoutCore['range'], palette: readonly string[]): SurfaceBand[];
/**
 * The surface's triangles (filled) or segments (wireframe) in box space;
 * `override` replaces one point's value (a drag preview).
 */
export declare function buildSurfaceGeometry(chartData: PptxChartData, layout: LayoutCore, palette: readonly string[], override?: {
    seriesIndex: number;
    pointIndex: number;
    value: number;
}): SurfaceGeometry;
export {};
//# sourceMappingURL=chart-3d-persp-surface.d.ts.map