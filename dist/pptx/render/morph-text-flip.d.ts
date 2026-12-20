/**
 * What a flip does to carried morph text.
 *
 * PowerPoint never mirrors text: a horizontally flipped shape paints its text
 * as the unflipped shape does, and a vertical flip turns it upside down about
 * its text rectangle (`text-flip-compensation`). So the text of a flipped
 * shape is the text of an UNFLIPPED shape turned by 180 degrees per vertical
 * flip, as long as its text rectangle mirrors onto itself (equal left and
 * right insets, and a geometry text rectangle centred across the box).
 *
 * A flip that changes between the slides therefore morphs like a rotation
 * that changes by 180 degrees. Measured on PowerPoint 16 (`CreateVideo`,
 * 60 fps, 720p): a "Lorem ipsum dolor" text box gaining `flipV` while it moves
 * turns its text 0 -> -13 -> -32 -> -53 -> -75 -> -96 -> -115 -> ... -> -180
 * degrees (anti-clockwise, never mirrored or squashed: the ink stays 318 px
 * long and 26 px tall on every frame), about the middle of its text; a filled
 * rounded rectangle gaining `flipV` does the same with its text while its body
 * flips edge-on. That is the half-turn rule `shortestRotationTarget` already
 * applies to a shape turning 0 -> 180.
 *
 * @module render/morph-text-flip
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** The turn (degrees) a vertical flip adds to an element's text. */
export declare function morphTextFlipTurn(element: Pick<PptxElement, 'flipVertical'>): number;
/**
 * The unflipped element whose text paints exactly where `element`'s does, or
 * `undefined` when there is none (an off-centre text rectangle). An unflipped
 * element is returned as it is.
 */
export declare function morphTextUpright(element: PptxElement): PptxElement | undefined;
/**
 * Whether a matched SHAPE (one that paints a body) gains or loses a flip
 * while holding the same text, so its text has to be carried apart from its
 * body (`morph-text-body`): the body flips edge-on, the text never squashes.
 * Such a pair is painted through the overlay even when nothing else about it
 * changes, since the split copies stand in for its ghost.
 */
export declare function morphShapeTextFlipChanges(from: PptxElement, to: PptxElement): boolean;
/**
 * The element rotations (degrees) the two halves of a carried text pair are
 * stated at on their first and last frames, each half keeping its own flips.
 * Their TEXT turns the short way from one half's text angle to the other's.
 */
export declare function morphCarriedTextRotations(from: PptxElement, to: PptxElement): {
    ghost: [number, number];
    incoming: [number, number];
};
//# sourceMappingURL=morph-text-flip.d.ts.map