/**
 * The size a viewer viewport offers its fitted slide, measured without whole-pixel rounding.
 *
 * `clientWidth` / `clientHeight` are snapped to whole CSS pixels, so a viewport laid out at
 * 801.5px reports 802 and a slide fitted to it is half a pixel wider than the box that holds
 * it. Every binding measures its viewport through this module (each wraps
 * {@link observeViewportClientSize} or {@link measureViewportClientSize} in its own reactive
 * primitive), so the measurement rule cannot drift between them.
 *
 * The exact size is only taken where it can be trusted: in a plain context, where nothing
 * transforms or CSS-zooms the viewport, `getBoundingClientRect()` is the laid-out border box in
 * the viewport's own CSS pixels (also under browser zoom). A CSS `transform` or `zoom` on the
 * viewport or an ancestor scales the rect, while the computed `width` / `height` stay local, so
 * the two disagree; the slide inside is then laid out and painted through that scale, where its
 * own layout rounding can move its edges by a fraction of a pixel. There a whole pixel is
 * reserved instead, as for a scrollbar.
 */
/** The layout metrics a viewport element reports, one value per axis. */
export interface ViewportBoxMetrics {
    /** `clientWidth` / `clientHeight`: padding box without scrollbars, snapped to whole pixels. */
    clientWidth: number;
    clientHeight: number;
    /** `offsetWidth` / `offsetHeight`: border box, snapped the same way. */
    offsetWidth: number;
    offsetHeight: number;
    /** `getBoundingClientRect()` size: the border box before snapping (and after transforms). */
    rectWidth: number;
    rectHeight: number;
    /**
     * Used border widths from `getComputedStyle`, which keep their fraction: under browser zoom
     * a `1px` border is 1.111px at 90%. Without them the borders are taken to be whole pixels.
     */
    borderLeft?: number;
    borderRight?: number;
    borderTop?: number;
    borderBottom?: number;
    /**
     * Used `width` / `height` from `getComputedStyle`, in local CSS pixels: the border box under
     * `box-sizing: border-box`, the content box otherwise. Missing or non-finite (`auto` on a box
     * without layout, a test DOM) falls back to the rect.
     */
    cssWidth?: number;
    cssHeight?: number;
    /** `box-sizing` from `getComputedStyle`; anything else counts as unknown. */
    boxSizing?: string;
    /** Used padding from `getComputedStyle`, needed to turn a content-box size into a border box. */
    paddingLeft?: number;
    paddingRight?: number;
    paddingTop?: number;
    paddingBottom?: number;
    /**
     * `element.currentCSSZoom` where the browser has it: the product of the CSS `zoom` of the
     * viewport and its ancestors (browser zoom is not part of it). Anything but 1 means the
     * context is zoomed.
     */
    cssZoom?: number;
}
export interface ViewportClientSize {
    width: number;
    height: number;
}
/**
 * The fractional client size of a viewport from its snapped and unsnapped metrics: what
 * `clientWidth` / `clientHeight` would report without rounding, in the viewport's local CSS
 * pixels, never more than the box actually holds. DOM-free so it is unit-testable;
 * {@link measureViewportClientSize} reads the metrics from an element.
 */
export declare function fractionalClientSize(metrics: ViewportBoxMetrics): ViewportClientSize;
/** Measure `element`'s fractional client size now (a synchronous layout read). */
export declare function measureViewportClientSize(element: HTMLElement): ViewportClientSize;
/**
 * Report `element`'s fractional client size now, synchronously, and again whenever it changes.
 *
 * The first report is made before this returns, so a binding that calls it before the browser
 * paints (a layout effect, a mount hook) never paints an unfitted slide. Returns a disposer.
 * Falls back to the single initial measurement where `ResizeObserver` does not exist (SSR,
 * some test DOMs).
 *
 * The client size changes with the content box (a border-box viewport's padding, a scrollbar)
 * and with the border box (a content-box viewport's padding), and a `ResizeObserver` watches
 * only one box, so both are observed. A size equal to the last report is not reported again,
 * so a resize both observers see is reported once.
 */
export declare function observeViewportClientSize(element: HTMLElement, onSize: (size: ViewportClientSize) => void): () => void;
//# sourceMappingURL=viewport-size.d.ts.map