/**
 * The geometry of PowerPoint's on-canvas picture crop.
 *
 * In crop mode two rectangles matter: the FRAME (the element's box, what stays
 * visible) and the IMAGE (the whole bitmap, cropped-away parts included).
 * `a:srcRect` ties them together: each inset is the fraction of the image cut
 * off that side, so `image = frame` grown by those fractions. Dragging a black
 * crop handle moves a frame edge while the image stays put; dragging inside the
 * frame pans the image while the frame stays put. Both reduce to "new frame,
 * new image, recompute the insets", which is all this module does.
 *
 * Everything here is in the element's own (unrotated) axes; a binding with a
 * rotated picture converts pointer deltas with {@link toElementAxes} first.
 *
 * @module render/picture-crop/crop-geometry
 */
import type { PptxElement } from 'ooxml-core/pptx';
import { type CropRect, type CropInsets, type CropElementUpdate } from 'ooxml-core/geometry';
export { imageRectFromCrop, cropUpdateFromRects, type CropRect, type CropInsets, type CropElementUpdate, } from 'ooxml-core/geometry';
/** One of the eight crop handles, named by compass direction. */
export type CropHandleId = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';
/** Smallest frame a handle drag may leave, in slide pixels. */
export declare const MIN_CROP_FRAME_PX = 8;
/** The element's current insets, missing ones read as zero. */
export declare function readCropInsets(el: PptxElement): CropInsets;
/** The element's box. */
export declare function cropFrameOf(el: PptxElement): CropRect;
/**
 * Where a crop drag starts: the frame and image when the pointer went down, in
 * DISPLAY terms (a flipped picture shows its `a:srcRect/@l` inset on the right)
 * and in the element's unrotated axes.
 */
export interface CropDragStart {
    frame: CropRect;
    image: CropRect;
    rotation: number;
    flipHorizontal: boolean;
    flipVertical: boolean;
}
/** Snapshot an element for a crop drag. */
export declare function beginCropDrag(el: PptxElement): CropDragStart;
/**
 * The element update for a new display frame/image pair: insets mapped back
 * to source sides, and the box moved so that, for a rotated picture, the
 * edges that did not move stay where they are on screen.
 */
export declare function finishCropUpdate(start: CropDragStart, frame: CropRect, image: CropRect): CropElementUpdate;
/**
 * Drag crop handle `handle` by (`dx`, `dy`) element-axis pixels. The frame edge
 * follows the pointer but stays on the image (no outward crop) and never
 * shrinks the frame below {@link MIN_CROP_FRAME_PX}.
 */
export declare function dragCropHandle(start: CropDragStart, handle: CropHandleId, dx: number, dy: number): CropElementUpdate;
/**
 * Pan the image by (`dx`, `dy`) behind a fixed frame. When the image covers
 * the frame the pan stops at the image's edges, as PowerPoint's does.
 */
export declare function panCropImage(start: CropDragStart, dx: number, dy: number): CropElementUpdate;
/** Convert a slide-space pointer delta into the element's rotated axes. */
export declare function toElementAxes(dx: number, dy: number, rotationDeg?: number): {
    dx: number;
    dy: number;
};
/** True when the element currently shows any crop or pad. */
export declare function hasCrop(el: PptxElement): boolean;
//# sourceMappingURL=crop-geometry.d.ts.map