/**
 * 2-D top-view grid builder for the surface chart kind (`c:surfaceChart`,
 * PowerPoint's "Contour" / "Wireframe Contour" types), plus the
 * `buildSurfaceViewModel` dispatcher between it and the isometric 3-D
 * builder (`c:surface3DChart`).
 *
 * Split out of `chart-surface-treemap.ts` (which re-exports
 * `buildSurfaceViewModel`) to keep that file's several chart-kind builders
 * each under the repo's per-file line budget.
 *
 * COM-verified against `charts-com.pptx` slides 9-10 (surface types 85/86,
 * "Contour" and "Wireframe Contour"): PowerPoint draws these as a flat,
 * head-on grid of value bands (category axis along the bottom, series axis
 * along the right, no Z axis), never as an isometric projection; a filled
 * band paints the whole cell, a wireframe one draws its outline only.
 *
 * Ported from:
 *   packages/react/src/viewer/utils/chart-surface-treemap.tsx  (renderSurfaceChart)
 *
 * @module chart-surface-flat
 */
import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ChartViewModel } from './chart-view-model.js';
/**
 * Build the view-model for a surface chart.
 *
 * Renders the flat, head-on 2-D grid PowerPoint draws for its "Contour" /
 * "Wireframe Contour" top-view types (`chartData.surfaceTopView`), and the
 * isometric 3-D-like projection for its "3-D Surface" / "3-D Surface
 * (Wireframe)" types otherwise. Mirrors `renderSurfaceChart` /
 * `renderIsometricSurfaceFallback` in React's `chart-surface-treemap.tsx`.
 */
export declare function buildSurfaceViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>): ChartViewModel;
//# sourceMappingURL=chart-surface-flat.d.ts.map