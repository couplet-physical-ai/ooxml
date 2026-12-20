/**
 * Mapping between an element's local pixel frame and slide space.
 *
 * Every binding paints an element as a box at `(x, y, width, height)` with
 * `transform: rotate(θ) scaleX(±1) scaleY(±1)` about its centre (OOXML flips
 * first, then rotates; see `element-style-transform.ts`). A local point `p`
 * therefore lands on the slide at `C + R·F·(p - c)`, where `C` is the box
 * centre on the slide, `c` the centre in local coordinates, `R` the rotation
 * and `F` the flip. The Edit Points overlay is drawn in plain slide space, so
 * it needs this in both directions: forward to place a handle, inverse to turn
 * a pointer position back into a local vertex position.
 *
 * @module render/edit-points/edit-points-frame
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { EditFrame, EditPoint } from './edit-points-types.js';
/** The frame `element` is painted in right now. */
export declare function editFrameFromElement(element: PptxElement): EditFrame;
/** Local frame point to slide space. */
export declare function editLocalToSlide(frame: EditFrame, point: EditPoint): EditPoint;
/** Slide space point to the local frame. */
export declare function editSlideToLocal(frame: EditFrame, point: EditPoint): EditPoint;
/**
 * The slide-space box that keeps every local point where it is on screen once
 * the element is re-anchored to the local bounds `[minX, maxX] x [minY, maxY]`.
 *
 * Re-anchoring moves the box centre from `c` to `c'` (the bounds' centre), so
 * the new top-left must be shifted by `R·F·(c' - c)` for the rotated, flipped
 * outline to stay put; without it a rotated shape would jump every time an
 * edit grew or shrank its bounds.
 */
export declare function reanchorEditFrame(frame: EditFrame, bounds: {
    minX: number;
    minY: number;
    maxX: number;
    maxY: number;
}): {
    x: number;
    y: number;
    width: number;
    height: number;
};
//# sourceMappingURL=edit-points-frame.d.ts.map