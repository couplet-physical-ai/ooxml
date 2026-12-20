/**
 * Where the text of a flipped shape is painted: the transform and pivot every
 * binding's text body layer applies inside the flipped container.
 *
 * Measured on PowerPoint 16 exports (`Slide.Export`, 1280 x 720) of text boxes
 * and filled shapes, left and right aligned, wrapping and `wrap="none"`, at
 * 0, 30 (authored 330 by the flip) and 120 (authored 240) degrees:
 *
 *   - `flipH` never mirrors the text: it reads at the shape's rotation, in the
 *     same place as in the unflipped shape (a left-aligned line stays left).
 *   - `flipV` turns the text upside down: a left-aligned, top-anchored line
 *     ends at the bottom right of its box, reading right to left; several
 *     lines keep their order bottom-up, so the whole block is turned 180
 *     degrees, not each line.
 *   - Both flips: the shape's own transform is a half turn, and the text turns
 *     with it (the same picture as `flipV` alone on a symmetric box).
 *   - On a right triangle (`rtTriangle`, whose text rectangle sits in its
 *     lower left), `flipV` moves the RECTANGLE with the geometry (to the upper
 *     left) and turns the text 180 degrees inside it. So the turn pivots on the
 *     text rectangle's centre, not the shape's.
 *
 * `getTextCompensationTransform` gives the transform; this module adds the
 * pivot. The text layer is the shape's whole box with the text rectangle and
 * insets as padding, so a horizontal mirror about the box centre would carry
 * an off-centre rectangle to the far side; about the rectangle's centre it
 * stays where the flipped geometry put it.
 *
 * @module render/text-flip-compensation
 */
import type { PptxElement } from 'ooxml-core/pptx';
/**
 * The horizontal centre of `element`'s text rectangle (geometry rectangle and
 * body insets), in px from its own left edge.
 */
export declare function textRectCentreX(element: PptxElement): number;
/**
 * The `transform-origin` the compensation turns about: `'center'` when the
 * text rectangle is centred in the box, else its centre in px.
 */
export declare function getTextCompensationOrigin(element: PptxElement): string;
/** The text layer's compensation as a CSS pair, or `undefined` for an unflipped shape. */
export interface TextCompensationStyle {
    transform: string;
    transformOrigin: string;
}
/**
 * The compensation transform and its origin, or `undefined` when the text
 * needs none.
 */
export declare function getTextCompensationStyle(element: PptxElement): TextCompensationStyle | undefined;
//# sourceMappingURL=text-flip-compensation.d.ts.map