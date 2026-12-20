/**
 * chart-ofpie-split.ts: split-membership + layout geometry for the pie-of-pie /
 * bar-of-pie chart (`c:ofPieChart`).
 *
 * Split out of `chart-ofpie.ts` to keep each module within the repo's ~300-LOC
 * limit. Resolves which of a single series' points move to the SECONDARY plot
 * (`resolveSecondaryIndices`), the per-slice angular spans (`sliceAngles`), and
 * the primary/secondary plot placement (`computeOfPieGeom`).
 *
 * @module chart-ofpie-split
 */
import type { PptxChartOfPieOptions, PptxElement } from 'ooxml-core/pptx';
/** Angular span (radians) of a single pie slice, with its bisector. */
export interface SliceAngle {
    start: number;
    end: number;
    mid: number;
}
/** Resolved plot placement for a pie-of-pie / bar-of-pie chart. */
export interface OfPieGeom {
    svgWidth: number;
    svgHeight: number;
    primaryCx: number;
    primaryCy: number;
    primaryR: number;
    secondaryCx: number;
    secondaryCy: number;
    secondaryR: number;
}
/**
 * Resolve which point indices belong to the secondary plot per `c:ofPieChart`
 * split rules: `pos` / `auto` (the last N points, default 2), `val` / `percent`
 * (points below a threshold), or `cust` (an explicit index list). Never returns
 * every point, so the primary pie always keeps at least one real slice.
 */
export declare function resolveSecondaryIndices(values: ReadonlyArray<number>, options: PptxChartOfPieOptions): Set<number>;
/**
 * Cumulative clockwise slice angles for a set of values, starting at
 * `startAngle` (radians, SVG orientation: 0 = 3 o'clock, positive = down).
 */
export declare function sliceAngles(values: ReadonlyArray<number>, startAngle?: number): SliceAngle[];
/** Compute the primary + secondary plot placement for a chart element. */
export declare function computeOfPieGeom(element: PptxElement, secondPieSize: number, toBar?: boolean): OfPieGeom;
//# sourceMappingURL=chart-ofpie-split.d.ts.map