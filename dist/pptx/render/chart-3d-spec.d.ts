/**
 * The pure, three-free description of a 3D chart that `<pptx-three-view>`
 * mounts (`kind: 'chart'`). Built from a chart element by
 * `buildChart3DSpecForElement`; consumed by `chart-3d-view-scene.ts`.
 *
 * The spec is deliberately built ON TOP of the existing flat 2D chart engine
 * (`buildChartViewModel`) rather than beside it: for a `bar3D` chart with
 * PowerPoint's own default `c:view3D/@rAngAx=1` (an oblique, not perspective,
 * projection - see `chart-3d-projection.ts`), the flat 2D fallback's plot
 * (gridlines, axis ticks, title, legend) is ALREADY pixel-correct and
 * perfectly undistorted (verified against `gt/chart-01.webp`), and its
 * `bar` cartesian layout already gets category/series positioning, gap
 * width and stacking exactly right. This spec reuses that chrome and those
 * front-face rectangles directly; `chart-3d-view-scene.ts` only has to draw
 * REAL boxes (instead of flat 2D parallelograms) behind the SAME chrome.
 *
 * @module chart-3d-spec
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { ObliqueChartLayout } from './chart-3d-oblique-layout.js';
import type { PerspChartLayout } from './chart-3d-persp-layout.js';
import type { PieChartLayout } from './chart-3d-pie-layout.js';
import type { Chart3DProjection } from './chart-3d-projection.js';
import type { ChartViewModel } from './chart-view-model-types.js';
/** The chart types the 3D chart scene renders (`surface` covers the 2D and 3D surface charts; see below). */
export declare const CHART_3D_TYPES: ReadonlySet<string>;
/**
 * A right-angle-axes `bar3D` chart laid out as a real box in world space
 * (walls, gridlines, bars, axis labels); see `chart-3d-oblique-layout.ts`.
 */
export interface Chart3DObliqueGeometry {
    kind: 'oblique';
    layout: ObliqueChartLayout;
}
/** A perspective (`rAngAx=0`) line / area chart on PowerPoint's box (`chart-3d-persp-layout.ts`). */
export interface Chart3DPerspGeometry {
    kind: 'perspective';
    layout: PerspChartLayout;
}
/** A 3-D Pie on PowerPoint's fitted perspective camera (`chart-3d-pie-layout.ts`). */
export interface Chart3DPieGeometry {
    kind: 'pie';
    layout: PieChartLayout;
}
/** A chart's 3D geometry; `null` when it has nothing to draw (no series or categories). */
export type Chart3DGeometry = Chart3DObliqueGeometry | Chart3DPerspGeometry | Chart3DPieGeometry | null;
export interface Chart3DSpec {
    /** The chart element the spec was built from (identity drives remounts). */
    element: PptxElement;
    width: number;
    height: number;
    chartType: string;
    projection: Chart3DProjection;
    /**
     * The full flat 2D view-model, reused for chrome (title, legend, axis
     * ticks, gridlines, area/plot fill). The scene draws these via
     * `chart-view-model-dom.ts`'s piece renderers and skips `vm.primitives`/
     * `vm.dataLabels` (the flat oblique bars/extrusion), replacing them with
     * real WebGL geometry from `geometry`.
     */
    vm: ChartViewModel;
    geometry: Chart3DGeometry;
    /** Category labels (authored, or 1..n when the chart has none). */
    categoryLabels: readonly string[];
}
/** Build the 3D spec for a chart element, or `null` when it is not a 3D chart. */
export declare function buildChart3DSpecForElement(element: PptxElement): Chart3DSpec | null;
//# sourceMappingURL=chart-3d-spec.d.ts.map