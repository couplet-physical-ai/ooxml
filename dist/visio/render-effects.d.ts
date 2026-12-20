import type { VisioMatrix, VisioShape } from 'ooxml-core/visio';
/**
 * Glow: the shape's outline in the glow colour, dilated by the glow size and blurred, drawn
 * beneath the shape. Soft edges: the shape's geometry masked by its own eroded, blurred alpha.
 * Reflection: a copy mirrored about the shape's bottom edge, faded by a gradient mask.
 */
export declare function renderShapeEffects(shape: VisioShape, paths: readonly SVGPathElement[], defs: SVGDefsElement, world: VisioMatrix): {
    below: SVGGElement[];
    geometryFilter?: string;
};
