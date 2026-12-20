/**
 * Axis chrome for the surface chart kind: category/series edge labels for
 * both projections, plus the value (Z) axis the 3-D isometric one alone
 * draws. COM-verified against `charts-com.pptx` slides 7-10 (surface types
 * 83-86): every one of the four surface subtypes labels its category and
 * series axes, and the two 3-D ones additionally draw a left-side numeric
 * value axis; the two top-view ("Contour") ones draw no value axis at all,
 * since a top-view surface has no Z dimension to show a scale for.
 *
 * Split out of `chart-surface-flat.ts` / `chart-surface-isometric.ts` to keep
 * each view-model builder under the repo's ~300-LOC budget.
 *
 * @module chart-surface-axes
 */
import type { PptxChartSeries } from 'ooxml-core/pptx';
import type { ValueRange } from './chart-view-model-scale.js';
import type { PlotLayout, SvgLine, SvgText } from './chart-view-model-types.js';
/** Category-axis (bottom) + series-axis (right) labels for the 2-D top-view grid. */
export declare function buildSurfaceTopViewAxisLabels(categoryLabels: ReadonlyArray<string>, series: ReadonlyArray<PptxChartSeries>, layout: PlotLayout): SvgText[];
/** Project a grid point at the given cell/row and z=0 to offset screen space. */
type Project = (col: number, row: number) => {
    screenX: number;
    screenY: number;
};
/**
 * Category/series edge labels for the isometric 3-D mesh, placed along the
 * two front-bottom receding edges the way PowerPoint draws them: category
 * labels trail the near-left edge (row = `rows`), series labels trail the
 * near-right edge (col = `cols`).
 */
export declare function buildSurfaceIsometricEdgeLabels(categoryLabels: ReadonlyArray<string>, series: ReadonlyArray<PptxChartSeries>, cols: number, rows: number, project: Project): SvgText[];
/**
 * Left-side numeric value (Z) axis for the isometric 3-D surface, drawn as a
 * plain vertical ladder (not iso-skewed, matching PowerPoint's own static
 * left axis) spanning the plot's full height with one tick per
 * `range.majorUnit`. 3-D surface only; a top-view surface has no value axis.
 */
export declare function buildSurfaceValueAxis(range: ValueRange, layout: PlotLayout): {
    gridlines: SvgLine[];
    axisLabels: SvgText[];
};
export {};
//# sourceMappingURL=chart-surface-axes.d.ts.map