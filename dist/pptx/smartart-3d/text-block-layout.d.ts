/**
 * Pure sizing of a SmartArt 3D label canvas (no `three`, no DOM), so it can be tested directly.
 *
 * A label's canvas used to be exactly the shape's text box, so text wider than the box (a long
 * word, a font substitution that is wider than the authored one), descenders, italic overhang and
 * lines spread past the box height were cut off at the canvas edge, and swapping to a shape with a
 * smaller text box clipped more. The canvas now grows symmetrically around the block centre to
 * hold the measured text, and the plane is enlarged by the same amount, so the glyphs do not move.
 *
 * @module smartart-3d/text-block-layout
 */
import type { SmartArt3DTextBlock } from '../render/smartart-3d-types.js';
/** Largest canvas side requested; GPUs guarantee at least 4096 for 2D textures. */
export declare const MAX_TEXTURE_SIDE = 4096;
/** Canvas pixels per world unit: dense enough for the device, never beyond the texture cap. */
export declare function textureScale(devicePixelRatio: number): number;
/** The sized label canvas: world-space plane size and the pixel size to draw it at. */
export interface TextBlockLayout {
    worldWidth: number;
    worldHeight: number;
    scale: number;
    pixelWidth: number;
    pixelHeight: number;
}
/**
 * Size the canvas for `block`. `measure(text)` is the line's width in world units at the block's
 * font. The plane is never smaller than the block's text box.
 */
export declare function layoutTextBlock(block: SmartArt3DTextBlock, measure: (text: string) => number, devicePixelRatio: number): TextBlockLayout;
//# sourceMappingURL=text-block-layout.d.ts.map