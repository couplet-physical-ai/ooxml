import type { SmartArt3DSolid } from './smartart-3d-solid-types.js';
import type { Point2 } from './smartart-3d-types.js';
/** A triangle list: 9 floats (3 xyz vertices) per triangle, normals alike. */
export interface SolidTriangles {
    positions: number[];
    normals: number[];
}
/** A planar cap to triangulate (outer ring + holes) at depth `z`. */
export interface SolidCap {
    ring: Point2[];
    holes: Point2[][];
    z: number;
    /** +1: faces the viewer (front), -1: faces away (back). */
    facing: 1 | -1;
}
/** Everything the three.js layer needs to build one solid. */
export interface SmartArt3DSolidGeometry {
    /** Bevel bands, painted with the shape's fill. */
    body: SolidTriangles;
    /** Extrusion walls, painted with the extrusion colour. */
    sides: SolidTriangles;
    frontCap: SolidCap;
    /** Back cap (extrusion colour), when the solid has any depth. */
    backCap?: SolidCap;
    /** Contour rims (front and back annuli, contour colour). */
    contourCaps: SolidCap[];
}
/**
 * Build the geometry for one solid from its mesh-local outline (and holes,
 * which are cut from the caps but not bevelled).
 */
export declare function buildSmartArt3DSolidGeometry(outline: readonly Point2[], holes: readonly Point2[][], solid: SmartArt3DSolid): SmartArt3DSolidGeometry;
//# sourceMappingURL=smartart-3d-solid-geometry.d.ts.map