/**
 * `ribbon-transitions` - the Transitions ribbon tab expressed as a pure
 * decision function, so a click on a preset means the same thing in all five
 * bindings.
 *
 * WHY shared: the tab is a set of MODIFIERS (duration, advance-on-click,
 * advance-after, apply-to-all) that only make sense combined with the preset
 * the user clicked. Every binding had re-decided that combination for itself,
 * and two of them (react, vue) never decided it at all: their controls wrote
 * component-local state and nothing reached the deck, so a picked transition
 * highlighted in the gallery and the saved `.pptx` carried no `p:transition`.
 * The preset list itself was five hand-copied arrays.
 *
 * The shape here is the repo's standard one: shared owns the DRAFT (what the
 * controls currently say), the READ (what a slide's transition says the
 * controls should show) and the CHANGE (the `PptxSlideTransition` fields a
 * commit writes). A binding renders the draft and hands the change to whatever
 * slide-mutation path it already has.
 *
 * @module render/ribbon-transitions
 */
import type { PptxSlide, PptxSlideTransition, PptxTransitionType } from 'ooxml-core/pptx';
/** One entry of the ribbon's transition gallery. */
export interface RibbonTransitionPreset {
    type: PptxTransitionType;
    labelKey: string;
}
/**
 * The gallery shown on the Transitions tab.
 *
 * Deliberately a SUBSET of `SLIDE_TRANSITION_OPTIONS` (which the inspector's
 * Type select uses): PowerPoint's ribbon shows a curated strip and its full
 * catalogue lives behind the gallery expander. Keeping the strip here keeps
 * the five bindings from drifting apart entry by entry, which they had already
 * begun to do.
 */
export declare const RIBBON_TRANSITION_PRESETS: readonly RibbonTransitionPreset[];
/** Seed value of the tab's Duration field, in seconds. */
export declare const DEFAULT_RIBBON_TRANSITION_DURATION_SEC = 0.7;
/** What the Advance-After field shows when no timed advance is set. */
export declare const NO_ADVANCE_AFTER_TEXT = "00:00.00";
/** Everything the Transitions tab's controls currently say. */
export interface RibbonTransitionDraft {
    /** The highlighted gallery entry. */
    type: PptxTransitionType;
    /** Duration field, in seconds. */
    durationSec: number;
    /** Advance Slide > On Mouse Click. */
    advanceOnClick: boolean;
    /** Advance Slide > After (whether the timed advance is armed at all). */
    advanceAfter: boolean;
    /** Advance Slide > After, as the `mm:ss.hh` text the field holds. */
    advanceAfterText: string;
}
/** The draft a tab starts from before any slide is read. */
export declare const EMPTY_RIBBON_TRANSITION_DRAFT: RibbonTransitionDraft;
/**
 * Parse the Advance-After field into milliseconds.
 *
 * Accepts `mm:ss.hh` (what the field seeds itself with), `ss.hh` and a plain
 * number of seconds, because all three are what a user actually types. Returns
 * null when the text cannot be read as a time, so a caller leaves the model
 * untouched rather than writing a NaN into `p:transition/@advTm`.
 */
export declare function parseAdvanceAfterMs(text: string): number | null;
/** Render a stored `advanceAfterMs` back into the field's `mm:ss.hh` text. */
export declare function formatAdvanceAfterText(advanceAfterMs: number | undefined): string;
/**
 * What the tab's controls should read for a given slide.
 *
 * A ribbon that never reads the slide back is a ribbon that lies after every
 * navigation: it keeps showing the last preset the user clicked even once they
 * have moved to a slide with a different transition.
 */
export declare function readRibbonTransitionDraft(slide: PptxSlide | undefined): RibbonTransitionDraft;
/**
 * The `PptxSlideTransition` fields a commit of the current draft writes.
 *
 * `advanceAfterMs` is set to `undefined` when the After box is unticked so the
 * merge clears a timed advance the deck already carried; leaving it out would
 * make unticking a silent no-op.
 */
export declare function ribbonTransitionUpdates(draft: RibbonTransitionDraft): Partial<PptxSlideTransition>;
/**
 * The complete transition a slide ends up with when the draft is committed on
 * top of whatever it already carried (direction, spokes, sound, raw XML).
 */
export declare function applyRibbonTransitionDraft(slide: PptxSlide | undefined, draft: RibbonTransitionDraft): PptxSlideTransition;
/**
 * Which slide indexes a commit touches: just the active one, or every slide
 * when Apply to All is armed.
 */
export declare function ribbonTransitionTargets(slideCount: number, activeIndex: number, applyToAll: boolean): number[];
//# sourceMappingURL=ribbon-transitions.d.ts.map