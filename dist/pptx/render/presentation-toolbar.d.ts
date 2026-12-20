/**
 * presentation-toolbar.ts: pure presentation-toolbar helpers shared across
 * bindings.
 *
 * Visibility (bottom-trigger-zone) math, auto-hide timing, pen/highlighter
 * colour swatches, and slide-counter formatting. The pointer listeners and
 * timers stay in each binding.
 */
/** Toolbar auto-hides after this many milliseconds of no mouse movement. */
export declare const AUTO_HIDE_DELAY_MS = 3000;
/**
 * The toolbar is shown when the mouse is within this fraction of the screen
 * height from the bottom (e.g., 0.15 = bottom 15%).
 */
export declare const BOTTOM_TRIGGER_FRACTION = 0.15;
/** Pen-tool colour swatches. */
export declare const PEN_COLORS: string[];
/** Highlighter-tool colour swatches. */
export declare const HIGHLIGHTER_COLORS: string[];
/**
 * Whether the toolbar should become visible based on mouse position relative to
 * the container's bottom trigger zone.
 */
export declare function isInBottomTriggerZone(mouseY: number, containerHeight: number, containerTop: number): boolean;
/** Whether enough time has passed since the last move to auto-hide. */
export declare function shouldAutoHide(lastMoveTimestamp: number, now: number): boolean;
/** Format a slide counter string like `"3 / 12"` (one-based). */
export declare function formatSlideCounter(currentSlide: number, totalSlides: number): string;
//# sourceMappingURL=presentation-toolbar.d.ts.map