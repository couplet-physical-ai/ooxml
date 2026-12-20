import type { PresenterConsoleViewState } from './present-controls-state.js';
import type { PresentationSnapshot } from './presentation-session-types.js';
import type { PresenterBox, PresenterSlideFit } from './presenter-chrome-metrics.js';
/**
 * Target on-screen width (CSS px) for the small "next slide" thumbnail in the
 * mobile presenter layout. The thumbnail is rendered by scaling the full
 * canvas down to this width; the height follows from the canvas aspect ratio.
 */
export declare const MOBILE_NEXT_THUMB_WIDTH = 132;
/** A scaled thumbnail box (CSS px) plus the scale factor used to derive it. */
export interface MobileThumbSize {
    /** Thumbnail width in CSS px. */
    width: number;
    /** Thumbnail height in CSS px (canvas height * scale). */
    height: number;
    /** Scale factor applied to the full canvas to reach `width`. */
    scale: number;
}
/**
 * Compute the next-slide thumbnail box for the mobile presenter, scaling a
 * `canvasWidth x canvasHeight` slide down to {@link MOBILE_NEXT_THUMB_WIDTH}.
 * Falls back to a 1:1 box of the target width when the canvas size is unknown
 * (non-positive), so callers never divide by zero or produce NaN.
 */
export declare function mobileNextThumbSize(canvasWidth: number, canvasHeight: number, targetWidth?: number): MobileThumbSize;
/**
 * Compact "3 / 12" slide-counter label for the mobile presenter header. Uses a
 * one-based current index; renders "0 / 0" when the deck is empty.
 */
export declare function mobileSlideCounter(currentIndex: number, total: number): string;
/**
 * Compute the elapsed milliseconds between `startTime` (epoch ms, or null when
 * the presentation has not started) and `now`. Returns 0 when no start time is
 * set or the clock has not advanced past the start.
 */
export declare function mobileElapsedSince(startTime: number | null, now: number): number;
/**
 * Format a millisecond duration as `MM:SS`, or `HH:MM:SS` once the elapsed
 * time reaches one hour. Sub-second values are floored; negative inputs are
 * treated as zero. Mirrors the desktop presenter `formatElapsed` so the mobile
 * timer reads identically.
 */
export declare function formatMobileElapsed(elapsedMs: number): string;
/**
 * The slots of the desktop console strip (`PRESENTER_CONSOLE_CONTROLS`) the
 * phone console shows, in strip order: the laser, pen, highlighter and eraser.
 * The phone mounts the same `pptx-ui-presenter-console` element limited to
 * these, so the tools keep the desktop's ids, icons, names and pressed state.
 * Without them a presenter on a phone could not draw or point at all, and the
 * audience display had nothing to mirror.
 */
export declare const MOBILE_PRESENTER_INK_CONTROLS: readonly string[];
/** The phone console's ink-tool strip state for `snapshot` (pressed = armed tool). */
export declare function mobilePresenterInkViewState(snapshot: PresentationSnapshot): Pick<PresenterConsoleViewState, 'active' | 'disabled' | 'controls'>;
/**
 * The snapshot patch a press on a phone ink tool asks for: arm the tool, or
 * disarm it when it was already armed (the desktop strip's rule). Null for an
 * id that is not one of {@link MOBILE_PRESENTER_INK_CONTROLS}.
 */
export declare function mobilePresenterInkRequest(id: string, snapshot: PresentationSnapshot): Pick<PresentationSnapshot, 'pointer'> | null;
/** Widest the phone console draws the current slide (CSS px). */
export declare const MOBILE_PRESENTER_SLIDE_MAX_WIDTH = 640;
/** Padding (CSS px) around the current slide inside its black pane. */
export declare const MOBILE_PRESENTER_MAIN_PADDING = 12;
/**
 * Slide width (CSS px) before the pane has been measured: narrower than any
 * phone, so the first frame never runs off the screen.
 */
export declare const MOBILE_PRESENTER_UNMEASURED_WIDTH = 296;
/** Which way the phone console lays out: one column, or slide beside the notes. */
export type MobilePresenterOrientation = 'portrait' | 'landscape';
/**
 * Inline styles for one region of the phone console (camelCase CSS properties).
 * A type alias, not an interface, so it stays assignable to style maps with an
 * index signature (Vue's `CSSProperties` takes custom properties).
 */
export type MobilePresenterRegionStyle = {
    display?: string;
    gridTemplateColumns?: string;
    gridTemplateRows?: string;
    gridTemplateAreas?: string;
    gridArea?: string;
    minWidth?: string;
    minHeight?: string;
    overflow?: string;
    padding?: string;
};
/** Everything the phone console's layout decides, for a binding to map onto its template. */
export interface MobilePresenterLayout {
    orientation: MobilePresenterOrientation;
    /** The current slide's box and the scale that draws the canvas in it. */
    slide: PresenterSlideFit;
    root: MobilePresenterRegionStyle;
    header: MobilePresenterRegionStyle;
    tools: MobilePresenterRegionStyle;
    main: MobilePresenterRegionStyle;
    next: MobilePresenterRegionStyle;
    notes: MobilePresenterRegionStyle;
    controls: MobilePresenterRegionStyle;
}
/** Landscape when the console is wider than tall; portrait until it is measured. */
export declare function mobilePresenterOrientation(host: PresenterBox): MobilePresenterOrientation;
/**
 * The phone console's current slide, fitted to its pane with the deck's aspect
 * ratio. `pane` is the pane's client size, padding included.
 *
 * Portrait fits the width (the column grows to the slide, and the notes take
 * what is left); landscape fits the width and the height, since the slide sits
 * beside the notes and the screen is short. The slide used to be drawn 640px
 * wide whatever the screen, so a phone cut it off at both edges. Ink points are
 * fractions of this box, so a binding sizes its capture element to it exactly.
 */
export declare function mobilePresenterSlideFit(canvas: PresenterBox, pane: PresenterBox, orientation: MobilePresenterOrientation): PresenterSlideFit;
/**
 * The phone console's layout for a console measuring `host` whose slide pane
 * measures `pane` (client sizes, padding included). In landscape the root
 * becomes a grid and each region takes its area, free to shrink inside it; in
 * portrait the regions keep the binding's own single column.
 */
export declare function mobilePresenterLayout(canvas: PresenterBox, host: PresenterBox, pane: PresenterBox): MobilePresenterLayout;
//# sourceMappingURL=presenter-mobile.d.ts.map