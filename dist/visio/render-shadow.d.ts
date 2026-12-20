import type { VisioMatrix, VisioShape } from 'ooxml-core/visio';
/**
 * A shape's outer shadow: its geometry painted in the shadow colour, offset in page space and
 * blurred, drawn beneath the shape. Offsets are page inches (Y up); the shape group may be
 * rotated or flipped, so the offset is mapped back through the inverse of its world transform.
 */
export declare function renderShadow(shape: VisioShape, paths: readonly SVGPathElement[], defs: SVGDefsElement, world: VisioMatrix): SVGGElement | undefined;
