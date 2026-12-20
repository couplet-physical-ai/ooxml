/**
 * The element transforms that carry a text mapping (`morph-text-frame`): the
 * frames a matched pair's two halves start and end on so their glyphs stay
 * laid over each other.
 *
 * Every transform is `translate(dx, dy) rotate(r) scale(sx, sy)`, followed by
 * the element's own flips and, for a TURNING pair, `translate(-tail)`, about
 * the element's own centre: the keyframe layout every morph journey shares.
 *
 * A pair standing at one rotation keeps the translation-only frames it always
 * had. A pair whose rotation CHANGES turns about a pivot instead. Measured on
 * PowerPoint 16 (`CreateVideo`, 60 fps, 720p), a 32 pt line in a box turning
 * 0 -> 40 degrees while its box widens 262 -> 520 pt and moves: the text is
 * never stretched with its box (its ink stays 324 px long on every frame),
 * and the point that travels in a STRAIGHT line is the middle of the text
 * (53% along its ink; within 0.9 px of the line at every frame, at the
 * rotation's own progress), not the box's centre, which would have swung the
 * line's start 25 px off that path. The two faces of a restyle turn the same
 * way, one glyph-aligned copy whose faces dissolve.
 *
 * The CSS function list interpolates each function on its own, so a pivot
 * that travels straight while the box turns about it is
 * `translate(A(t) - centre) rotate(r(t)) scale(s(t)) translate(-pivot)`:
 * the trailing translation lays the pivot on the element's centre, which the
 * leading one then carries along the straight path. Both halves share the
 * path, the angle and (up to the mapping's own ratio) the scale, so they stay
 * glyph over glyph on every frame.
 *
 * @module render/morph-text-transform
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** A slide point, in px. */
export interface MorphPoint {
    x: number;
    y: number;
}
/**
 * How the outgoing half's text maps onto the incoming half's: a point at
 * `from + v` (slide px) corresponds to `to + scale * v`.
 */
export interface MorphTextAlignment {
    from: MorphPoint;
    to: MorphPoint;
    scaleX: number;
    scaleY: number;
    /**
     * The rotation (degrees) BOTH halves stand at, when it is not zero. The
     * anchors and scales are then in the boxes' own, unrotated coordinates, and
     * `centres` holds the two boxes' centres the rotation turns them about.
     */
    rotation?: number;
    centres?: {
        from: MorphPoint;
        to: MorphPoint;
    };
    /**
     * Set when the halves stand at DIFFERENT rotations: each half's rotation
     * and the pivot (in its own unrotated slide frame) the text turns about.
     * `centres` is then always set. `pivots.to` is the image of `pivots.from`
     * under the mapping.
     */
    turn?: {
        from: number;
        to: number;
        pivots: {
            from: MorphPoint;
            to: MorphPoint;
        };
    };
}
/**
 * A `translate(dx, dy) scale(sx, sy)` about the element's own centre, then
 * (for a turning pair) `translate(-tail)`: `tail` is the pivot's offset from
 * the element's centre in its unrotated, unflipped-as-painted frame.
 */
export interface MorphTextTransform {
    dx: number;
    dy: number;
    sx: number;
    sy: number;
    tail?: MorphPoint;
}
/** Where a turning half's pivot stands on the slide, at its own rotation. */
export declare function pivotOnSlide(centre: MorphPoint, pivot: MorphPoint, rotation: number): MorphPoint;
/**
 * The incoming half's STARTING transform: it is painted at its own geometry and
 * has to begin with its text laid over the outgoing text.
 */
export declare function morphTextIncomingStart(alignment: MorphTextAlignment, to: PptxElement): MorphTextTransform;
/**
 * The ghost's ENDING transform: it is painted at the outgoing geometry and has
 * to end with its text laid over the incoming text.
 */
export declare function morphTextGhostEnd(alignment: MorphTextAlignment, from: PptxElement): MorphTextTransform;
/**
 * The incoming half's ENDING transform: its own geometry. Only a turning
 * pair's differs from no transform at all, since its frames carry a pivot.
 */
export declare function morphTextIncomingEnd(alignment: MorphTextAlignment, to: PptxElement): MorphTextTransform;
/** The ghost's STARTING transform: its own geometry (see {@link morphTextIncomingEnd}). */
export declare function morphTextGhostStart(alignment: MorphTextAlignment, from: PptxElement): MorphTextTransform;
/**
 * The `translate(-tail)` that closes a turning frame's function list, after
 * the element's flips (so the tail is negated along a flipped axis), or `''`.
 * A vertically flipped element paints its text turned half way round (see
 * `morph-text-flip`), so its tail, measured on that turned text, is negated
 * once more.
 */
export declare function morphTextTail(transform: MorphTextTransform, element: Pick<PptxElement, 'flipHorizontal' | 'flipVertical'>): string;
//# sourceMappingURL=morph-text-transform.d.ts.map