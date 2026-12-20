/**
 * chart-interaction-pie.ts: drag-to-value math for a pie / doughnut slice.
 *
 * A pie slice has no vertical value axis to invert (chart-canvas-drag.ts's
 * `ChartValueDrag` model does not apply), so dragging instead follows the
 * ANGLE under the pointer: grabbing a slice's trailing edge and sweeping it
 * changes that point's share of the whole, and every other slice renormalises
 * automatically because a slice's angle is its value's share of the series
 * total. `buildPieDragGeometry` reuses `computePieLayout` (the exact function
 * `buildPieViewModel` lays the disc out with) so the centre/radius can never
 * drift from what is actually on screen.
 *
 * @module chart-interaction-pie
 */
import type { PptxChartData } from 'ooxml-core/pptx';
/** Geometry a pie/doughnut slice drag needs, resolved once at drag start. */
export interface PieDragGeometry {
    cx: number;
    cy: number;
    /** Series 0's current values (a pie/doughnut chart plots a single series). */
    values: readonly number[];
    pointIndex: number;
    /** Absolute angle (radians) of the first slice's leading edge. */
    startAngle: number;
}
/**
 * Resolve the drag geometry for series 0's slice at `pointIndex`, or `null`
 * when `chartData` is not a pie/doughnut, has no series, or the index is out
 * of range. `element` is the chart's frame box (EMU-agnostic width/height, the
 * same units `PptxElement.width/height` and `computePieLayout` use).
 */
export declare function buildPieDragGeometry(element: {
    width: number;
    height: number;
}, chartData: PptxChartData, pointIndex: number): PieDragGeometry | null;
/**
 * New value for a slice given the pointer's angle (radians, same convention
 * as {@link PieDragGeometry.startAngle}/`leadingAngle`) and the series'
 * values. The slice's leading edge stays put; the span from there to the
 * pointer's angle becomes the slice's new share of the series total, and
 * {@link shareToValue} converts that share back to an absolute value holding
 * every other (unchanged) slice's value fixed.
 *
 * Split out of {@link resolvePieDragValue} so the interactive 3D pie scene
 * (`pie-chart-3d-drag.ts`) can reuse the SAME renormalisation formula from a
 * pointer angle it derives its own way (a raycast against the pie's plane,
 * rather than `atan2` over a 2D view-box position), so a dragged pie3D wedge
 * renormalises identically to its flat SVG counterpart.
 */
export declare function resolvePieSliceShareValue(pointerAngle: number, leadingAngle: number, values: readonly number[], pointIndex: number): number;
/**
 * New value for the dragged slice given the pointer's (view-box) position.
 * See {@link resolvePieSliceShareValue} for the renormalisation itself; this
 * wrapper only derives the pointer's angle and the slice's own leading edge
 * from the 2D drag geometry.
 */
export declare function resolvePieDragValue(geometry: PieDragGeometry, pointerX: number, pointerY: number): number;
//# sourceMappingURL=chart-interaction-pie.d.ts.map