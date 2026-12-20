import type { ThreeViewOverflow, ThreeViewSize } from './types.js';
/** Largest overflow on any one side, as a fraction of the element box. */
export declare const MAX_THREE_VIEW_OVERFLOW = 0.5;
/** No overflow. */
export declare const NO_THREE_VIEW_OVERFLOW: ThreeViewOverflow;
/**
 * The overflow of points in normalised device coordinates (x right, y up,
 * the element box spanning -1..1 on both axes).
 */
export declare function threeViewOverflowFromNdc(points: readonly {
    x: number;
    y: number;
}[]): ThreeViewOverflow;
/** Whether an overflow reaches past any edge. */
export declare function hasThreeViewOverflow(overflow: ThreeViewOverflow | null | undefined): boolean;
/** Whether two overflows differ. */
export declare function threeViewOverflowChanged(a: ThreeViewOverflow, b: ThreeViewOverflow): boolean;
/** The drawing buffer size of a view grown by its overflow. */
export declare function overflowPixelSize(size: ThreeViewSize, overflow: ThreeViewOverflow): {
    width: number;
    height: number;
};
/**
 * The camera view offset (three's `setViewOffset` arguments) that frames the
 * grown buffer: the element box stays the camera's full frame, and the
 * sub-window starts `left`/`top` before it and is correspondingly larger.
 */
export declare function overflowViewOffset(size: ThreeViewSize, overflow: ThreeViewOverflow): {
    fullWidth: number;
    fullHeight: number;
    x: number;
    y: number;
    width: number;
    height: number;
};
/**
 * CSS for the canvas of a view with an overflow: percentages of the element
 * box, so it tracks the box without re-measuring. Empty for no overflow.
 */
export declare function overflowCanvasCss(overflow: ThreeViewOverflow): string;
//# sourceMappingURL=view-overflow.d.ts.map