/**
 * PowerPoint's right-angle-axes (`c:view3D/@rAngAx=1`) 3D bar chart, laid out
 * as a real box in world space and drawn with an oblique projection.
 *
 * Measured against PowerPoint's own COM export of the ground-truth deck
 * (`e2e/fixtures/three-d-parity/gt/chart-01..06.webp`):
 *
 * - The plot is a box `W x H x D`: X along the category axis (value axis for a
 *   horizontal `c:barDir="bar"` chart), Y up, Z receding from the front edge
 *   of the floor. A world point `(x, y, z)` lands on screen at
 *   `(ox + x + z sin(rotY), oy - y - z sin(rotX))`: the front plane is drawn
 *   flat, depth shears up and to the right.
 * - A bar's depth equals its width, and each depth ROW is
 *   `barWidth * (1 + gapDepth / 100)` deep with the bar centred in it. Clustered
 *   and stacked charts have one row; `standard` puts each series on its own
 *   row, series 1 at the front.
 * - Gridlines run along the back wall and along the wall or floor that holds
 *   the value axis; there are no wall fills or outlines.
 * - Value labels sit 13.5pt off the front edge of the value axis; category
 *   (and `standard` series) labels 14pt off theirs.
 * - The value axis has NO headroom: data topping out at exactly 5 gets a 0..5
 *   axis (a 2D chart would get 0..6).
 *
 * The box fills a plot region calibrated from the same exports and is
 * centred in it where it does not fill it (a multi-row `standard` box, whose
 * height follows its width).
 *
 * @module chart-3d-oblique-layout
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { ObliqueChartLayout } from './chart-3d-oblique-types.js';
import type { ChartViewModel } from './chart-view-model-types.js';
export type { ObliqueLabel } from './chart-3d-oblique-labels.js';
export type { ObliqueBar, ObliqueChartLayout, ObliqueGridline, ObliqueTaper, } from './chart-3d-oblique-types.js';
/** Chart px of a world point. */
export declare function obliqueToScreen(layout: Pick<ObliqueChartLayout, 'origin' | 'shear'>, p: readonly [number, number, number]): {
    x: number;
    y: number;
};
/** The resolved oblique layout for a `bar3D` chart element, or `null`. */
export declare function computeObliqueBarLayout(element: PptxElement, vm: ChartViewModel): ObliqueChartLayout | null;
//# sourceMappingURL=chart-3d-oblique-layout.d.ts.map