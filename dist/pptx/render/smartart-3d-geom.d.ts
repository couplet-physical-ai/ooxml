/**
 * Three.js SmartArt renderer - pure geometry & colour helpers.
 *
 * Outline builders (rect, rounded-rect, circle), colour-contrast picking, and
 * SVG-path/polygon-point parsing used by `buildSmartArt3DModel`. No `three`
 * import; fully unit-testable.
 */
import type { Point2 } from './smartart-3d-types.js';
/** Parse a `"0 0 W H"` viewBox string into `{ width, height }`. */
export declare function parseViewBox(viewBox: string): {
    width: number;
    height: number;
};
/**
 * Build a (optionally rounded) rectangle outline centred on the origin (y-up).
 *
 * @param width  Full footprint width.
 * @param height Full footprint height.
 * @param radius Corner radius; 0 yields sharp corners.
 * @param segments Arc segments per rounded corner.
 */
export declare function roundedRectOutline(width: number, height: number, radius: number, segments?: number): Point2[];
/** Build a circle outline centred on the origin. */
export declare function circleOutline(radius: number, segments?: number): Point2[];
/** Parse an SVG polygon `points` string (`"x,y x,y …"`) into points (y-down). */
export declare function parsePolygonPoints(points: string): Point2[];
/**
 * Parse a simple SVG path (`M`/`L`/`H`/`V`, with curve commands reduced to
 * their end point) into a poly-line of absolute points (y-down). The SmartArt
 * layout engine only emits straight-segment connector paths, so this covers the
 * real input without a full path parser.
 */
export declare function parsePathPoints(d: string): Point2[];
/** Axis-aligned bounding box / centroid of a set of points. */
export declare function boundsOf(points: Point2[]): {
    cx: number;
    cy: number;
    width: number;
    height: number;
};
export { parseHex, contrastTextColor } from './color-contrast.js';
//# sourceMappingURL=smartart-3d-geom.d.ts.map