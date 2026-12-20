/**
 * Cubic Bezier helpers for the Edit Points model: evaluation, splitting,
 * tight bounds, nearest-point projection, and the conversions that fold
 * quadratics and elliptical arcs into cubics.
 *
 * @module render/edit-points/edit-points-bezier
 */
import type { EditPoint } from './edit-points-types.js';
/** A cubic from `p0` to `p3` with controls `p1`, `p2`. */
export interface CubicBezier {
    p0: EditPoint;
    p1: EditPoint;
    p2: EditPoint;
    p3: EditPoint;
}
/** The point at parameter `t` (0..1). */
export declare function cubicPointAt(c: CubicBezier, t: number): EditPoint;
/** Split at `t` (de Casteljau); both halves together trace the original. */
export declare function splitCubic(c: CubicBezier, t: number): [CubicBezier, CubicBezier];
/** Tight bounds of a cubic (not the looser hull of its control points). */
export declare function cubicBounds(c: CubicBezier): {
    minX: number;
    minY: number;
    maxX: number;
    maxY: number;
};
/**
 * The parameter of the point on the cubic nearest `target`: a coarse sample
 * followed by a few rounds of local refinement, plenty for picking where a
 * user grabbed a segment.
 */
export declare function nearestCubicParam(c: CubicBezier, target: EditPoint): number;
/** Parameter of the point on segment `a`..`b` nearest `target`. */
export declare function nearestLineParam(a: EditPoint, b: EditPoint, target: EditPoint): number;
/** A quadratic `p0 -> q -> p2` as the identical cubic's two control points. */
export declare function quadToCubicControls(p0: EditPoint, q: EditPoint, p2: EditPoint): {
    c1: EditPoint;
    c2: EditPoint;
};
/**
 * An axis-aligned elliptical arc as a run of cubics (one per <= 90 degrees),
 * parameterised the way the geometry engine draws `a:arcTo`: the point at
 * angle `a` is `(cx + rx cos a, cy + ry sin a)`.
 */
export declare function ellipseArcToCubics(cx: number, cy: number, rx: number, ry: number, startRad: number, sweepRad: number): Array<{
    c1: EditPoint;
    c2: EditPoint;
    end: EditPoint;
}>;
/**
 * An SVG `A` command (from the current point) as cubics, via the standard
 * endpoint-to-centre conversion (SVG 1.1 appendix F.6). Rotated ellipses are
 * supported for completeness even though the preset engine never emits one.
 */
export declare function svgArcToCubics(from: EditPoint, rxIn: number, ryIn: number, xAxisRotationDeg: number, largeArc: boolean, sweep: boolean, to: EditPoint): Array<{
    c1: EditPoint;
    c2: EditPoint;
    end: EditPoint;
}>;
//# sourceMappingURL=edit-points-bezier.d.ts.map