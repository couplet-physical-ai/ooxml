/**
 * What a binding draws while a picture is in crop mode, as one descriptor.
 *
 * The overlay is a layer positioned exactly over the picture's box, rotated
 * with it, with overflow visible. Inside it, in the box's own pixels:
 * - `ghost`: the WHOLE image, drawn dimmed, clipped so it shows only outside
 *   the frame (the cropped-away part PowerPoint greys out). It is also the
 *   pan target: dragging it moves the image behind the frame.
 * - `frame`: the crop frame outline (the box itself).
 * - `handles`: the eight black crop handles, corner L-shapes and edge bars,
 *   each with its own box, SVG path, cursor and handle id.
 *
 * Handle sizes are divided by the stage zoom so they stay the same size on
 * screen at every zoom level, like selection handles do.
 *
 * @module render/picture-crop/crop-overlay
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { CropHandleId } from './crop-geometry.js';
/** A box relative to the picture's top-left, in slide pixels. */
export interface CropOverlayBox {
    left: number;
    top: number;
    width: number;
    height: number;
}
/** One crop handle to draw. */
export interface CropOverlayHandle extends CropOverlayBox {
    id: CropHandleId;
    /** Black filled SVG path in the handle box's own coordinates. */
    path: string;
    cursor: string;
}
/** The whole crop-mode overlay. */
export interface CropOverlayDescriptor {
    ghost: CropOverlayBox & {
        /**
         * CSS `clip-path` for the ghost WRAPPER (a box at left/top/width/height):
         * everything except the frame.
         */
        clipPath: string;
        /**
         * CSS transform for the `<img>` INSIDE the wrapper (filling it), mirroring
         * a flipped picture; '' when not flipped. Kept off the wrapper so the
         * clip's hole stays in display coordinates.
         */
        transform: string;
        opacity: number;
    };
    frame: CropOverlayBox;
    handles: CropOverlayHandle[];
}
/** Screen-pixel length of a corner handle arm / an edge bar. */
export declare const CROP_HANDLE_LENGTH_PX = 18;
/** Screen-pixel thickness of a crop handle. */
export declare const CROP_HANDLE_THICKNESS_PX = 5;
/** Opacity of the cropped-away (outside the frame) part of the image. */
export declare const CROP_GHOST_OPACITY = 0.4;
/** The crop-mode overlay for `el` at stage zoom `zoom` (1 = 100%). */
export declare function buildCropOverlay(el: PptxElement, zoom?: number): CropOverlayDescriptor;
//# sourceMappingURL=crop-overlay.d.ts.map