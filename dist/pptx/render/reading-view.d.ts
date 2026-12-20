import type { PresentationKeyBuffer, PresentationKeyInput } from './presentation-keymap.js';
/**
 * Marks the reading-view root in every binding.
 *
 * A neutral data attribute rather than a class or a test id: `e2e/` addresses
 * all five viewers through one selector, and a class name is a styling decision
 * each binding is entitled to make differently.
 */
export declare const READING_VIEW_ATTR = "data-pptx-reading-view";
/** Marks the "3 / 12" slide counter inside the reading-view nav bar. */
export declare const READING_VIEW_COUNTER_ATTR = "data-pptx-reading-view-counter";
/** Marks the scaled slide surface inside the reading view. */
export declare const READING_VIEW_STAGE_ATTR = "data-pptx-reading-view-stage";
/** Whether the reading view is on screen, and which slide it is showing. */
export interface ReadingViewState {
    open: boolean;
    /** Zero-based index into the deck's visible slides. */
    slideIndex: number;
}
/** The reading view closed, showing nothing. */
export declare const CLOSED_READING_VIEW: ReadingViewState;
/**
 * Open the reading view on `slideIndex`.
 *
 * Clamped rather than validated: entering from the ribbon while the deck is
 * empty, or on a stale index after a slide was deleted, should show the first
 * slide, not throw at the user.
 */
export declare function openReadingView(slideIndex: number, slideCount: number): ReadingViewState;
/** The reading view closed, discarding its position. */
export declare function closeReadingView(): ReadingViewState;
/** A navigation intent a binding can raise from a key, a click or a tap. */
export type ReadingViewCommand = {
    command: 'next';
} | {
    command: 'previous';
} | {
    command: 'first';
} | {
    command: 'last';
}
/** Jump to a zero-based slide index. */
 | {
    command: 'goto';
    slideIndex: number;
} | {
    command: 'exit';
} | {
    command: 'none';
};
/**
 * Translate a key press into a reading-view command.
 *
 * Delegates to the slide-show key table so the two views cannot disagree about
 * what Page Down does, then drops everything Reading View has no surface for.
 * The slide-show-only keys (pen, laser, blackout, rehearsal, "All Slides") are
 * mapped to `none` rather than silently falling through to navigation: a reader
 * pressing Ctrl+P wants their browser's print dialog, and swallowing the chord
 * to activate a pen that this view does not draw would be worse than ignoring
 * it.
 *
 * `buffer` carries PowerPoint's "type a slide number, then Enter" jump. Pass
 * one buffer for as long as the view stays open.
 */
export declare function mapReadingViewKey(input: PresentationKeyInput, buffer?: PresentationKeyBuffer): ReadingViewCommand;
/** What a binding should do with a key press while the reading view is open. */
export interface ReadingViewKeyHandling {
    command: ReadingViewCommand;
    /**
     * Stop the key reaching the editor's own shortcut handler underneath.
     *
     * Reading View covers the editor but does not unmount it, and every binding
     * listens for editor shortcuts on `window`. Without this, an arrow key both
     * turned the page AND nudged the selected shape behind the overlay, so
     * merely reading a deck silently edited it. Bindings must listen in the
     * CAPTURE phase and call `stopPropagation()` when this is true.
     */
    swallow: boolean;
    /** Also cancel the browser default, which for Space/arrows is scrolling. */
    preventDefault: boolean;
}
/**
 * Decide how to treat one key press while the reading view is open.
 *
 * Modifier chords are deliberately let through untouched: Ctrl+P must still
 * reach the browser's print dialog and F12 its dev tools. Everything else is
 * swallowed, because Reading View is modal over the editor and a bare Delete
 * arriving at the canvas underneath would destroy a shape the reader cannot
 * even see.
 */
export declare function handleReadingViewKey(input: PresentationKeyInput, buffer?: PresentationKeyBuffer): ReadingViewKeyHandling;
/**
 * Apply a command, returning the next state.
 *
 * Advancing past the last slide closes the view, which is what PowerPoint does:
 * Reading View has no "end of slide show" screen, it simply hands the reader
 * back to Normal. Going back from the first slide holds instead of closing, so
 * an over-eager Page Up cannot lose someone's place.
 */
export declare function applyReadingViewCommand(state: ReadingViewState, command: ReadingViewCommand, slideCount: number): ReadingViewState;
/** Whether the "previous" control should be available. */
export declare function canGoPrevious(state: ReadingViewState): boolean;
/**
 * Whether the "next" control should be available.
 *
 * True on the last slide too: there, next means "leave", and PowerPoint keeps
 * the arrow live for exactly that.
 */
export declare function canGoNext(state: ReadingViewState, slideCount: number): boolean;
/** A width/height pair, in CSS pixels. */
export interface ReadingViewBox {
    width: number;
    height: number;
}
/**
 * Scale that fits `canvas` inside `viewport` without cropping it.
 *
 * Reading View letterboxes rather than fills: a 16:9 deck read in a 4:3 window
 * must not have its edges cut off, because unlike a slide show there is no
 * second monitor to blame and the reader cannot scroll. Returns 0 for a
 * degenerate box so a binding rendering before its first layout pass draws
 * nothing instead of an element scaled by Infinity.
 */
export declare function readingViewFitScale(canvas: ReadingViewBox, viewport: ReadingViewBox, padding?: number): number;
//# sourceMappingURL=reading-view.d.ts.map