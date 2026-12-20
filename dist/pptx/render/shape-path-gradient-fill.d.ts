import type { RectPathGradientStop } from './path-gradient-rect.js';
/** The geometry a shape-path gradient is painted on. */
export interface ShapePathGradientGeometry {
    shapeType: string;
    width: number;
    height: number;
    adjustments?: Record<string, number> | undefined;
}
/**
 * The CSS `background-image` for a `path="shape"` gradient on a preset,
 * or `undefined` when the outline cannot be scaled (holes, an unknown preset),
 * in which case the caller keeps its approximation.
 *
 * @param focus - the gradient focus as fractions (0-1) of the box
 */
export declare function buildOutlineShapePathGradient(stops: readonly RectPathGradientStop[], geometry: ShapePathGradientGeometry, focus: {
    x: number;
    y: number;
}): string | undefined;
//# sourceMappingURL=shape-path-gradient-fill.d.ts.map