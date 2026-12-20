import { type VisioMatrix, type VisioShape } from 'ooxml-core/visio';
/**
 * Bevel: the shape's filled geometry becomes a height field and is lit.
 *
 * The geometry's alpha is blurred (the blur reads as a smooth distance to the edge), a transfer
 * table from `bevelHeightTable` turns that distance into the bevel type's profile height, and
 * `feDiffuseLighting` lights it with the directional light fitted to the shape's
 * `BevelLightingType` (`bevelLight`). Only the departure from the flat face is kept: black where
 * the surface is darker than the face, white where it is brighter, scaled by the material. The
 * powder materials add a white lift. Straight edges follow the profile; corners are rounded by the
 * blur where Visio mitres them, and the strength changes slightly with zoom because SVG lighting
 * works on device pixels. See `bevel-shading.ts` for what was measured and what was shaped by eye.
 */
export declare function renderBevel(shape: VisioShape, paths: readonly SVGPathElement[], defs: SVGDefsElement, world: VisioMatrix, 
/** The filter region when the paths were projected beyond the flat shape's box. */
box?: {
    x: number;
    y: number;
    width: number;
    height: number;
}): SVGGElement | undefined;
/**
 * 3-D rotation: a parallel projection of the flat shape about its centre, as a matrix on a wrapper
 * group. A shape with perspective or an extrusion is drawn through `solidRender` instead: its
 * outline is projected point by point, and this wrapper (`projected`) then carries only what stays
 * flat in that mode (text, pictures), see `flatContent`. Visio's own SVG export ignores the
 * rotation, its raster export draws it.
 */
export declare function rotation3dWrapper(shape: VisioShape, projected?: boolean): SVGGElement | undefined;
/**
 * The container for text and pictures of a shape drawn from projected paths: the pinhole
 * projection of the shape's box fitted by one affine matrix (`projectionMatrix`), so the content
 * follows the perspective's overall foreshortening and shear but not its convergence.
 */
export declare function flatContent(shape: VisioShape, world: VisioMatrix): SVGGElement;
/**
 * The container for the children of a group that is turned in 3-D: the group's projection fitted
 * by one matrix (exact for a parallel rotation, an affine fit for perspective), so every child is
 * turned with the group about the group's centre. A child's own rotation composes inside it.
 */
export declare function groupChildrenWrapper(shape: VisioShape, world: VisioMatrix): SVGGElement | undefined;
