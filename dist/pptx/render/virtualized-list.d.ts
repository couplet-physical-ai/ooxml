/** Framework-neutral virtual-list range used by every thumbnail sidebar. */
export interface VirtualizedRange {
    startIndex: number;
    endIndex: number;
    totalHeight: number;
    offsetY: number;
    visibleRange: {
        start: number;
        end: number;
    };
}
export declare const DEFAULT_VIRTUAL_OVERSCAN = 5;
export declare const SLIDE_VIRTUALIZATION_THRESHOLD = 50;
/** Viewport height assumed before the scroll container has been laid out. */
export declare const DEFAULT_VIRTUAL_VIEWPORT_HEIGHT = 600;
/** Compute the rendered item window for fixed-height virtual lists. */
export declare function computeVirtualRange(totalItems: number, itemHeight: number, scrollTop: number, viewportHeight: number, overscan?: number): VirtualizedRange;
/** True when two ranges render the same rows at the same place. */
export declare function sameRenderedWindow(a: VirtualizedRange, b: VirtualizedRange): boolean;
/** The list a virtual window lays out: `totalItems` rows of `itemHeight` pixels. */
export interface VirtualListShape {
    totalItems: number;
    itemHeight: number;
    overscan?: number;
}
/** Frames, timers and the clock a virtual window runs on; replaceable in tests. */
export interface FrameScheduler {
    /** Run `callback` before the next paint. */
    request(callback: () => void): unknown;
    cancel(handle: unknown): void;
    /** Run `callback` after `ms` milliseconds; defaults to `setTimeout`. */
    delay?(callback: () => void, ms: number): unknown;
    cancelDelay?(handle: unknown): void;
    /** Milliseconds on a monotonic clock; defaults to `performance.now`. */
    now?(): number;
}
/** Deferred row fills wait this long after the last scroll event. */
export declare const DEFERRED_FILL_SETTLE_MS = 120;
/** Deferred row fills stop for the frame once they have taken this long. */
export declare const DEFERRED_FILL_FRAME_BUDGET_MS = 8;
/**
 * The scroll window of one virtual list. Every binding's thumbnail rail holds
 * one: scroll and resize events are read at most once per frame, and
 * `onChange` fires only when the rendered rows change, so a rail re-renders
 * when a row enters or leaves, not on every scroll event.
 */
export interface VirtualWindow {
    /** The window last computed. */
    readonly range: VirtualizedRange;
    /** Track a scroll container; `null` stops tracking the current one. */
    attach(container: HTMLElement | null): void;
    /** Lay out a new item count or height; recomputes now. */
    setShape(shape: VirtualListShape): void;
    /**
     * Scroll the container the least distance that shows row `index` whole,
     * then recompute now, so the caller renders the window around that row in
     * the same update.
     */
    reveal(index: number, behavior?: ScrollBehavior): void;
    /**
     * Run `fill` for row `key` once scrolling has paused, a frame's budget at a
     * time, so a fast scroll paints row shells at frame rate and fills the rows
     * still in view when it stops. A new request for a key replaces its pending
     * one. A fill that returns `true` only schedules its work (a framework
     * renders the row later), so it ends the frame's fills: the budget cannot
     * see that work.
     */
    defer(key: string, fill: () => boolean | void): void;
    /** Drop the pending fill of a row that left the window. */
    cancelDeferred(key: string): void;
    /** Stop listening and drop any pending frame and fill. */
    destroy(): void;
}
/** Create the scroll window for a fixed-height virtual list. */
export declare function createVirtualWindow(shape: VirtualListShape, onChange: (range: VirtualizedRange) => void, frames?: FrameScheduler): VirtualWindow;
//# sourceMappingURL=virtualized-list.d.ts.map