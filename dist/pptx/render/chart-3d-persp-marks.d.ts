/**
 * Marks of the perspective 3D line / area charts (`chart-3d-persp-layout.ts`)
 * as box-space prisms: a polygon in the category/value (x/y) plane extruded
 * through a depth range, which is how PowerPoint draws both families
 * (`gt/chart-10..13`):
 *
 * - 3-D Area: one slab per series, the area polygon down to the baseline,
 *   `markDepth` deep and centred in its row. Stacked groupings share one row
 *   and stack each series on the running sum (`percentStacked` normalised).
 * - 3-D Line: one ribbon per series in its own row, the polyline thickened
 *   by a hairline so the tape has an edge to see.
 *
 * @module chart-3d-persp-marks
 */
import type { PptxBar3DShape, PptxChartData } from 'ooxml-core/pptx';
import type { ObliqueTaper } from './chart-3d-oblique-types.js';
import type { PerspChartLayout } from './chart-3d-persp-layout.js';
export interface PerspPrism {
    seriesIndex: number;
    /** The bar's category, for a per-point mark (a bar); absent for a whole-series slab or ribbon. */
    pointIndex?: number;
    color: string;
    /** Polygon in box x/y, counter-clockwise. */
    outline: Array<[number, number]>;
    z0: number;
    z1: number;
    /**
     * A bar's `c:shape` (cylinder / cone / pyramid and the `...ToMax` slices);
     * absent or `box` extrudes the outline. The shape is inscribed in the
     * outline's bounding box, as with right-angle axes.
     */
    shape?: PptxBar3DShape;
    /** Width of a shaped bar at its baseline / value end, 0-1 (see `obliqueBarTaper`). */
    taper?: ObliqueTaper;
    /** The bar runs along box x (a horizontal bar chart) rather than y. */
    horizontal?: boolean;
}
type LayoutCore = Pick<PerspChartLayout, 'kind' | 'grouping' | 'view' | 'range' | 'valueScale' | 'categoryX' | 'rowDepth' | 'markDepth' | 'colors' | 'horizontal'>;
/** Position of a value along the value axis (box y, or box x for horizontal bars), clipped to the axis. */
export declare function perspValueY(layout: Pick<LayoutCore, 'range' | 'valueScale'>, v: number): number;
/** Depth range of a row's mark. */
export declare function perspRowSpan(layout: Pick<LayoutCore, 'rowDepth' | 'markDepth'>, row: number): [number, number];
/**
 * The prisms for a line or area chart; `override` replaces one point's value
 * (a live drag preview).
 */
export declare function buildPerspPrisms(chartData: PptxChartData, layout: LayoutCore, override?: {
    seriesIndex: number;
    pointIndex: number;
    value: number;
}): PerspPrism[];
export {};
//# sourceMappingURL=chart-3d-persp-marks.d.ts.map