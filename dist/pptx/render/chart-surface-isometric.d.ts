/**
 * Isometric-projection view-model builder for the surface chart kind
 * (`c:surface3DChart`, PowerPoint's "3-D Surface" / "3-D Surface
 * (Wireframe)" types).
 *
 * Split out of `chart-surface-treemap.ts` (which re-exports the dispatcher
 * that calls this) to keep that file's several chart-kind builders each
 * under the repo's per-file line budget.
 *
 * COM-verified against `charts-com.pptx` slides 7-8 (surface types 83/84):
 * PowerPoint draws a static left-side numeric value axis, category labels
 * trailing the near-left receding edge, series labels trailing the
 * near-right one, and a value-band legend (never a per-series one). A
 * wireframe surface omits every facet's fill, drawing mesh edges only.
 *
 * Ported from:
 *   packages/react/src/viewer/utils/chart-surface-treemap.tsx  (renderIsometricSurfaceFallback)
 *
 * @module chart-surface-isometric
 */
import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ChartViewModel } from './chart-view-model.js';
/**
 * Build the view-model for a surface chart's isometric 3-D-like projection.
 *
 * Mirrors `renderIsometricSurfaceFallback` in React's `chart-surface-treemap.tsx`.
 */
export declare function buildIsometricSurfaceViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>): ChartViewModel;
//# sourceMappingURL=chart-surface-isometric.d.ts.map