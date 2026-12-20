import { type Projection, type VisioMatrix, type VisioShape } from 'ooxml-core/visio';
/** A shape drawn through the point-by-point projection (perspective and/or extrusion). */
export interface SolidRender {
    projection: Projection;
    /** Inches per local unit, so a depth in inches becomes local units. */
    unit: number;
    /** Where the projected shape, its extrusion and its contour can reach, in local units. */
    bounds: {
        x: number;
        y: number;
        width: number;
        height: number;
    };
}
/**
 * Perspective cannot be expressed as an SVG matrix, and an extrusion needs the projected outline,
 * so a shape with either is drawn from projected polylines (curves flattened). Without them the
 * 3-D rotation stays a matrix on a wrapper group (`rotation3dWrapper`).
 */
export declare function solidRender(shape: VisioShape, world: VisioMatrix): SolidRender | undefined;
/** Scale a #rrggbb colour: below 1 darkens, above 1 lightens towards white. */
export declare function shadeColor(hex: string, factor: number): string;
/**
 * The extrusion (back outline, then side faces far to near) and the contour (the extruded outline
 * widened by the contour size, drawn first so only its outer part shows), as one group to put
 * under the shape's own paths. Side shading is fitted to a few of Visio's renders, not its lighting.
 */
export declare function renderSolid(shape: VisioShape, solid: SolidRender, projectedPaths: readonly string[]): SVGGElement | undefined;
