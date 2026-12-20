import type { PicturePlacement } from 'ooxml-core/docx';
/** A floating object's rectangle on its page, in CSS pixels. */
export interface FloatBox {
    x: number;
    y: number;
    width: number;
    height: number;
}
export type FloatHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';
export declare const FLOAT_HANDLES: readonly FloatHandle[];
export declare const MIN_FLOAT_SIZE = 16;
/** One arrow press moves a selected float by this much (Ctrl+arrow moves 1px). */
export declare const NUDGE_PX = 6;
/**
 * Resizes `start` by dragging `handle` by (`dx`, `dy`). Corner handles keep the aspect ratio when
 * `lockAspect` is set (pictures), averaging the two axes the way Word's proportional resize
 * feels; edge handles change one dimension. The opposite edge or corner stays fixed.
 */
export declare function resizeBox(start: FloatBox, handle: FloatHandle, dx: number, dy: number, lockAspect: boolean, rotation?: number): FloatBox;
export declare function moveBox(start: FloatBox, dx: number, dy: number): FloatBox;
/**
 * The placement that puts a float at `box`: offsets from the frame origin, with any alignment
 * dropped (the offset now says where it is). Wrapping, anchoring and frames are kept.
 */
export declare function placementAt(placement: PicturePlacement | undefined, box: FloatBox, origin: {
    x: number;
    y: number;
}): PicturePlacement;
