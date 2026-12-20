/**
 * chart-3d-depth.ts: pseudo-3D depth treatment for the flat chart engine.
 *
 * The shared chart engine projects `bar3D` / `line3D` / `area3D` with their 2D
 * geometry (folded onto `bar` / `line` / `area`); a `pie3D` has its own view
 * model (`chart-view-model-pie3d.ts`). This module
 * layers a lightweight oblique-projection depth pass on top of that flat output,
 * driven by the chart's `c:view3D` parameters (`rotX`, `rotY`, `depthPercent`),
 * so a 3D chart reads as 3D instead of collapsing to a flat plot.
 *
 * The pass is deliberately additive: it inserts shaded "extrusion" primitives
 * BEHIND the existing flat marks (top + side faces for bars, an offset ribbon
 * for line/area). It never mutates the
 * front-face geometry, so interactivity (`part` refs, value-drag) is unchanged.
 *
 * @module chart-3d-depth
 */
import type { PptxChartView3D } from 'ooxml-core/pptx';
import type { Chart3DSurfaces } from './chart-3d-surfaces.js';
import type { BarFacePictureContext } from './chart-bar3d-face-picture.js';
import type { ChartViewModel } from './chart-view-model.js';
export type { BarFacePictureContext } from './chart-bar3d-face-picture.js';
/** Oblique depth offset vector (px) derived from the chart's view3D. */
export interface DepthVector {
    dx: number;
    dy: number;
    magnitude: number;
}
/**
 * Resolve the oblique depth vector from `c:view3D`. `rotY` drives the horizontal
 * skew, `rotX` the vertical skew, `depthPercent` the magnitude. Absent values
 * fall back to PowerPoint-like defaults so an untagged 3D chart still gets depth.
 */
export declare function computeDepthVector(view3D: PptxChartView3D | undefined): DepthVector;
/**
 * Apply a pseudo-3D depth pass to a flat view-model for a 3D chart type. Returns
 * a new view-model whose `primitives` are prefixed with shaded extrusion faces;
 * non-3D types (or unsupported kinds) return the input unchanged.
 */
export declare function applyChart3DDepth(vm: ChartViewModel, chartType: string, view3D: PptxChartView3D | undefined, surfaces?: Chart3DSurfaces, grouping?: 'clustered' | 'stacked' | 'percentStacked', picture?: BarFacePictureContext): ChartViewModel;
//# sourceMappingURL=chart-3d-depth.d.ts.map