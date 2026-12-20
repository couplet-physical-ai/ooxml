/**
 * Framework-agnostic touch-gesture state machine for the viewer canvas.
 *
 * Recognises three gestures from raw DOM `TouchEvent`s and emits callbacks:
 *   - Pinch-to-zoom: two-finger spread/pinch, scaled by the distance ratio.
 *   - Swipe: single-finger horizontal swipe (slide navigation).
 *   - Long-press: single-finger hold (context-menu trigger).
 *
 * The recogniser holds all mutable pinch/swipe/long-press state internally and
 * exposes four event handlers plus a `cancel()`. The listener attach/detach
 * lifecycle (and any framework reactivity) stays in each binding; only this
 * pure state machine is shared.
 *
 * @module touch-gestures
 */
/** The minimum horizontal distance (px) to recognise a swipe. */
export declare const SWIPE_THRESHOLD_PX = 50;
/** Maximum vertical deviation (px) for a swipe to still count. */
export declare const SWIPE_MAX_VERTICAL_PX = 100;
/** The hold duration (ms) for a long-press. */
export declare const LONG_PRESS_DURATION_MS = 500;
/** If the finger moves more than this (px) during a hold, cancel the long-press. */
export declare const LONG_PRESS_MOVE_TOLERANCE_PX = 10;
/** The subset of a DOM `Touch` this state machine reads. */
export interface TouchPoint {
    readonly clientX: number;
    readonly clientY: number;
}
/** The subset of a DOM `TouchEvent` this state machine reads. */
export interface TouchEventLike {
    readonly touches: ArrayLike<TouchPoint>;
    readonly changedTouches: ArrayLike<TouchPoint>;
    readonly preventDefault: () => void;
}
/** Compute the Euclidean distance between two touch points. */
export declare function getTouchDistance(t1: TouchPoint, t2: TouchPoint): number;
/**
 * Clamp a scale value into the allowed zoom range. The bounds are parameters
 * (not imported constants) to keep this module framework- and binding-agnostic.
 */
export declare function clampScale(value: number, minScale: number, maxScale: number): number;
export interface TouchGestureCallbacks {
    /** Called continuously during a pinch gesture with the new (clamped) scale. */
    onPinchZoom?: (newScale: number) => void;
    /** Called when a horizontal swipe is detected. direction: -1 = left, 1 = right. */
    onSwipe?: (direction: -1 | 1) => void;
    /** Called when a long-press is detected, with the press coordinates. */
    onLongPress?: (clientX: number, clientY: number) => void;
}
export interface TouchGestureConfig {
    /** Returns the current zoom scale; used as the baseline for pinch gestures. */
    getScale: () => number;
    /** Minimum zoom scale for clamping. */
    minScale: number;
    /** Maximum zoom scale for clamping. */
    maxScale: number;
    /** Gesture-event callbacks. */
    callbacks: TouchGestureCallbacks;
}
export interface TouchGestureRecognizer {
    readonly onTouchStart: (e: TouchEventLike) => void;
    readonly onTouchMove: (e: TouchEventLike) => void;
    readonly onTouchEnd: (e: TouchEventLike) => void;
    readonly onTouchCancel: () => void;
    /** Cancel any pending long-press timer and reset transient pinch state. */
    readonly cancel: () => void;
}
/**
 * Create a stateful touch-gesture recogniser. The returned handlers mirror the
 * React viewer's native `touch*` listeners exactly, including `preventDefault()`
 * on the pinch path and the `setTimeout`-based long-press timer.
 */
export declare function createTouchGestureRecognizer(config: TouchGestureConfig): TouchGestureRecognizer;
//# sourceMappingURL=touch-gestures.d.ts.map