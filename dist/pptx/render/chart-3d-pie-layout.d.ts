/**
 * PowerPoint's 3-D Pie (`c:pie3DChart`) as a disc in the perspective chart
 * camera (`chart-3d-persp-view.ts`), fitted to `gt/chart-14,15`:
 *
 * - The pie is a puck of radius 1 and thickness `0.23` (box `2 x 0.23 x 2`,
 *   scaled by `c:view3D/@hPercent`), pitched `0.91 * rotX` toward the viewer
 *   (27.2 degrees fitted for rotX 30) and seen from `1.38` box diagonals: a
 *   closer camera than the cartesian charts use, so the front of the pie is
 *   visibly larger than the back.
 * - The first slice starts at 12 o'clock (plus `c:firstSliceAng`) and slices
 *   run clockwise seen from above.
 * - The unexploded puck fits the plot rect; exploding shrinks the radius by
 *   `1 / (1 + explosion)` and moves each slice out along its bisector by its
 *   own explosion, so an exploded pie keeps the same footprint.
 *
 * @module chart-3d-pie-layout
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { PerspView } from './chart-3d-persp-view.js';
import type { ChartViewModel } from './chart-view-model-types.js';
export interface PieSlice {
    pointIndex: number;
    value: number;
    color: string;
    /** Clockwise from 12 o'clock, radians. */
    startAngle: number;
    endAngle: number;
    /** Box-space offset of the exploded slice. */
    offset: {
        x: number;
        z: number;
    };
}
export interface PieChartLayout {
    view: PerspView;
    /** Box-space centre of the pie's top face (its bottom face sits on y = 0). */
    center: {
        x: number;
        y: number;
        z: number;
    };
    radius: number;
    thickness: number;
    slices: PieSlice[];
}
/** Box (x, z) of the rim at `angle` (clockwise from 12 o'clock) for a pie centred at (cx, cz). */
export declare function pieRimPoint(cx: number, cz: number, radius: number, angle: number): {
    x: number;
    z: number;
};
/**
 * The flat pie's view model is square (its 2D render letterboxes a square
 * viewBox into the frame); the 3D scene draws across the whole frame, so
 * widen it to the element's own aspect, keeping the centred title and legend
 * centred.
 */
export declare function widenPieViewModel(vm: ChartViewModel, element: PptxElement): ChartViewModel;
/** The 3-D pie layout of a `pie3D` chart element, or `null`. */
export declare function computePieChartLayout(element: PptxElement, vm: ChartViewModel): PieChartLayout | null;
//# sourceMappingURL=chart-3d-pie-layout.d.ts.map