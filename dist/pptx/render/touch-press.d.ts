/**
 * Framework-agnostic long-press and double-tap recogniser for touch and pen.
 *
 * iOS Safari fires no `contextmenu` on a long-press and `dblclick` is unreliable
 * for touch, so every control that relies on those events has no touch path of
 * its own (issue #290). This state machine reads pointer-event-shaped objects and
 * reports:
 *   - a long-press: the pointer held for {@link TOUCH_LONG_PRESS_MS} without
 *     moving more than {@link TOUCH_LONG_PRESS_MOVE_PX};
 *   - a double-tap: two short taps within {@link TOUCH_DOUBLE_TAP_MS} and
 *     {@link TOUCH_DOUBLE_TAP_DISTANCE_PX} of each other.
 *
 * Mouse pointers are ignored: a mouse already fires real `contextmenu` and
 * `dblclick` events. The DOM wiring (listeners, synthetic events, click
 * suppression) is `installTouchPress` in `touch-press-dom.ts`.
 *
 * @module touch-press
 */
/** The hold duration (ms) of a long-press. */
export declare const TOUCH_LONG_PRESS_MS = 500;
/** Moving further than this (px) during the hold cancels the long-press. */
export declare const TOUCH_LONG_PRESS_MOVE_PX = 10;
/** The longest gap (ms) between two taps that still makes a double-tap. */
export declare const TOUCH_DOUBLE_TAP_MS = 300;
/** The furthest (px) the second tap may land from the first. */
export declare const TOUCH_DOUBLE_TAP_DISTANCE_PX = 24;
/** The subset of a DOM `PointerEvent` the recogniser reads. */
export interface TouchPressPointer {
    readonly pointerId: number;
    readonly pointerType: string;
    readonly clientX: number;
    readonly clientY: number;
    /** Milliseconds; any monotonic clock (the DOM's `timeStamp`). */
    readonly timeStamp: number;
    /** `false` for a secondary pointer of a multi-touch gesture. */
    readonly isPrimary?: boolean;
}
/** A recognised gesture, with where it happened and what it started on. */
export interface TouchPressGesture<T> {
    readonly clientX: number;
    readonly clientY: number;
    /** The value passed to `onPointerDown` with the press (usually its target). */
    readonly target: T;
}
export interface TouchPressCallbacks<T> {
    onLongPress?: (gesture: TouchPressGesture<T>) => void;
    onDoubleTap?: (gesture: TouchPressGesture<T>) => void;
}
export interface TouchPressRecognizer<T> {
    /** Starts tracking a press. `target` is handed back with the gesture. */
    readonly onPointerDown: (event: TouchPressPointer, target: T) => void;
    readonly onPointerMove: (event: TouchPressPointer) => void;
    /** Returns the gesture the release completed, if any. */
    readonly onPointerUp: (event: TouchPressPointer) => 'double-tap' | 'long-press' | null;
    /** A cancelled pointer, a scroll or a native menu: forget the press. */
    readonly cancel: () => void;
}
/** True for the pointer types the recogniser handles (touch and pen). */
export declare function isTouchPressPointer(pointerType: string): boolean;
/**
 * Creates a recogniser. `sameTarget` decides whether two taps hit the same
 * control (default: identity), so a double-tap never spans two slide cards.
 */
export declare function createTouchPressRecognizer<T>(callbacks: TouchPressCallbacks<T>, sameTarget?: (a: T, b: T) => boolean): TouchPressRecognizer<T>;
//# sourceMappingURL=touch-press.d.ts.map