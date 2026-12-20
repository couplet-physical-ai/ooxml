/** Smallest zoom the automatic fit may choose; the status bar slider reaches it as well. */
export declare const AUTO_FIT_MIN = 25;
/**
 * The zoom Word for the web and mobile apply on their own: a page wider than the space the canvas
 * offers is scaled to that width, anything else stays at 100%. Returns undefined when the canvas has
 * not been laid out yet (zero width), so callers keep the current zoom.
 */
export declare function autoFitZoom(availableWidth: number, pageWidth: number): number | undefined;
/** Pinch scale applied to the zoom at the gesture start, rounded and kept inside the slider range. */
export declare function pinchZoom(startPercent: number, scale: number, min: number, max: number): number;
