/**
 * Polygon outlines for the two native SVG primitives the 2D SmartArt
 * projection draws directly (`RenderedShapeKind` `'rect'` and `'ellipse'`),
 * for the three.js flat/bevel SmartArt renderer, which needs a concrete
 * outline rather than an SVG primitive.
 *
 * @module render/smartart-3d-primitive-outline
 */
import type { Point2 } from './svg-path-flatten.js';
/**
 * Outline of an axis-aligned rectangle, optionally with rounded corners, as a
 * closed polygon (first point repeated at the end, matching
 * {@link flattenSvgPath}'s convention). `rx` is clamped to at most half the
 * smaller side.
 */
export declare function rectOutline(x: number, y: number, width: number, height: number, rx: number, cornerSegments?: number): Point2[];
/** Outline of an axis-aligned ellipse as a closed polygon. */
export declare function ellipseOutline(cx: number, cy: number, rx: number, ry: number, segments?: number): Point2[];
//# sourceMappingURL=smartart-3d-primitive-outline.d.ts.map