/** Pure touch-gesture math: pinch zoom, tap/drag/long-press classification, hit tolerance. */
export interface TouchPoint {
    readonly x: number;
    readonly y: number;
}
/** Movement under this many CSS pixels still counts as a tap or a held finger. */
export declare const TOUCH_SLOP = 8;
/** A finger held still this long (ms) opens the context menu. */
export declare const LONG_PRESS_MS = 500;
/** Extra hit radius (CSS px) around thin shapes for a finger. */
export declare const TOUCH_HIT_RADIUS = 14;
export declare const MIN_ZOOM = 0.1;
export declare const MAX_ZOOM = 8;
export declare function pinchDistance(a: TouchPoint, b: TouchPoint): number;
export declare function pinchMidpoint(a: TouchPoint, b: TouchPoint): TouchPoint;
export declare function clampZoom(zoom: number, min?: number, max?: number): number;
/** Zoom after the fingers moved from `startDistance` apart to `distance` apart. */
export declare function pinchZoom(startZoom: number, startDistance: number, distance: number, min?: number, max?: number): number;
export interface TouchRect {
    readonly left: number;
    readonly top: number;
    readonly width: number;
    readonly height: number;
}
/** Where a screen point sits inside a rectangle, as a 0..1 fraction on each axis. */
export declare function pointFraction(point: TouchPoint, rect: TouchRect): TouchPoint;
/**
 * How far to scroll so the content point at `fraction` of `rect` (the paper after zooming) sits
 * under the screen point `target`. Anchoring on the paper keeps its fixed margins out of the maths.
 */
export declare function pinchScrollDelta(fraction: TouchPoint, rect: TouchRect, target: TouchPoint): TouchPoint;
export type TouchPhase = 'tap' | 'long-press' | 'drag' | 'pending';
/** Tap (released quickly, still), long-press (held still), drag (moved) or pending (held, short). */
export declare function classifyTouch(input: {
    moved: number;
    elapsed: number;
    released: boolean;
    slop?: number;
    longPressMs?: number;
}): TouchPhase;
/** Hit radius in px: fingers get a wider one than a mouse or pen. */
export declare function hitTolerance(pointerType: string): number;
/** Probe offsets (centre first, then two rings) for finding a thin shape near a finger. */
export declare function hitProbes(radius: number): TouchPoint[];
