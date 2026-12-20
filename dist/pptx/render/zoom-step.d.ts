/**
 * One zoom step, for every binding's zoom controls.
 *
 * The status-bar and ribbon +/- buttons are the same control in all five
 * bindings, but each binding owned its own step: React, Vue and Angular added
 * 0.1 to the scale while Vanilla and Svelte multiplied it by 1.25, so the same
 * click zoomed 10% in three apps and 25% in the other two. Nothing tied the
 * five numbers together, which is why they diverged silently.
 *
 * React's additive step is the reference (100% means fit-to-viewport there, so
 * the readout reads 100/110/120% and lands on round numbers). These helpers
 * are the single definition of it; a binding that needs percentages rather
 * than a scale factor uses the `*Percent` pair, which is the same arithmetic.
 *
 * @module render/zoom-step
 */
/** Scale added or removed by one press of zoom in / zoom out. */
export declare const ZOOM_STEP = 0.1;
/**
 * Smallest user zoom: 10% of fit (PowerPoint's Normal view also stops at 10%).
 *
 * Every zoom entry point clamps here: the buttons, Ctrl+wheel, pinch and
 * `setZoom`. Zooming below fit leaves room around the slide. (PowerPoint's
 * percentage is of the slide's actual size; this one is of fit, so on most
 * screens it goes a little lower than PowerPoint's.)
 */
export declare const MIN_ZOOM_SCALE = 0.1;
/** Largest user zoom the controls will step up to (500%). */
export declare const MAX_ZOOM_SCALE = 5;
/** Clamp a user zoom scale into {@link MIN_ZOOM_SCALE}..{@link MAX_ZOOM_SCALE}. */
export declare function clampZoomScale(scale: number): number;
/** The scale one zoom-in press moves to, clamped. */
export declare function zoomInScale(scale: number): number;
/** The scale one zoom-out press moves to, clamped. */
export declare function zoomOutScale(scale: number): number;
/** Smallest zoom percentage the controls will step down to. */
export declare const ZOOM_MIN_PERCENT: number;
/** Largest zoom percentage the controls will step up to. */
export declare const ZOOM_MAX_PERCENT: number;
/** The percentage one zoom-in press moves to, clamped. */
export declare function zoomInPercent(percent: number): number;
/** The percentage one zoom-out press moves to, clamped. */
export declare function zoomOutPercent(percent: number): number;
//# sourceMappingURL=zoom-step.d.ts.map