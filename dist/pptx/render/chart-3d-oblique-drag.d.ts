import type { ObliqueBar, ObliqueChartLayout } from './chart-3d-oblique-layout.js';
/** Whether a bar in this layout can be value-dragged. */
export declare function isObliqueBarDraggable(layout: Pick<ObliqueChartLayout, 'grouping'>): boolean;
/**
 * The value after dragging by a pointer delta, in chart px (`dx` right,
 * `dy` down).
 */
export declare function obliqueDragValue(layout: Pick<ObliqueChartLayout, 'horizontal' | 'range' | 'valueScale'>, startValue: number, dx: number, dy: number): number;
/**
 * A bar's extent along the value axis after a drag to `value` (the baseline
 * end stays put), clipped to the axis, in the layout's world units.
 */
export declare function obliqueDraggedExtent(layout: Pick<ObliqueChartLayout, 'range' | 'valueScale'>, value: number): {
    from: number;
    length: number;
};
/** `bar` with its value-axis extent (and taper) replaced: a live drag preview. */
export declare function obliqueBarAtValue(layout: Pick<ObliqueChartLayout, 'horizontal' | 'range' | 'valueScale'>, bar: ObliqueBar, value: number): ObliqueBar;
//# sourceMappingURL=chart-3d-oblique-drag.d.ts.map