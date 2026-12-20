import type { EditorView } from 'prosemirror-view';
import type { CropInsets } from 'ooxml-core/geometry';
type Side = 'l' | 't' | 'r' | 'b';
/**
 * Moves `sides` of `crop` by a pointer move of (dx, dy) CSS pixels on a picture whose whole size
 * is `whole`; with no sides, the picture moves under the crop. Returns `crop` when the move would
 * leave less than `MIN_PX` showing.
 */
export declare function dragCrop(crop: CropInsets, sides: readonly Side[], dx: number, dy: number, whole: {
    widthPx: number;
    heightPx: number;
}): CropInsets;
/** Whether crop mode is on (for the picture at `pos`, when given). */
export declare function isCropping(pos?: number): boolean;
/** Ends crop mode, applying the crop. */
export declare function endCropMode(): void;
/**
 * Starts crop mode on the picture at `pos`. Returns false (nothing starts) when it is not a
 * croppable picture shown on the editing surface.
 */
export declare function startCropMode(view: EditorView, pos: number): boolean;
export {};
