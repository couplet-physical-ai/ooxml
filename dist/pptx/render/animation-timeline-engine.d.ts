/**
 * `animation-timeline-engine`  -  `TimelineEngine`, a pure stateful controller
 * that tracks which click-group is active and computes per-element visibility +
 * active CSS animation. No DOM, no RAF; the binding drives `advance()` from its
 * own playback loop and applies the resulting CSS.
 *
 * @module render/animation-timeline-engine
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { ElementBuildStateOptions } from './animation-build.js';
import type { AnimationRenderContext } from './animation-render-context.js';
import type { AnimationTimeline, TimelineClickGroup, ElementAnimationState } from './animation-timeline-types.js';
/**
 * Options for {@link TimelineEngine.getElementStates}. Re-exported alias of
 * {@link ElementBuildStateOptions} so callers can import it from the engine.
 */
export type ElementStatesOptions = ElementBuildStateOptions;
/**
 * Stateful engine that tracks which click-group we are on and
 * which elements should be visible/animated/hidden.
 */
export declare class TimelineEngine {
    private readonly timeline;
    private currentGroupIndex;
    /**
     * Map of elementId → CSS animation string for all animations
     * that have been triggered so far (cumulative).
     */
    private readonly activeAnimations;
    /**
     * Map of elementId → the most recently applied step carrying a staged-build
     * or colour-target descriptor. Used to surface `build` / `animatesFill` /
     * `animatesStroke` on {@link ElementAnimationState}.
     */
    private readonly activeSteps;
    /** End-state projection for backward navigation, independent of active paint metadata. */
    private readonly committedOpacity;
    private readonly activeOpacity;
    private opacityClockBase;
    /**
     * Cumulative (oldest-first) history of fired chart-build steps per element,
     * keyed by elementId. See {@link StepApplicationState.chartRevealHistory}
     * (`animation-sequence-gating`) for why this is separate from
     * {@link activeSteps}: a per-series/per-category build fires ONE step per
     * stage against the SAME chart elementId, so only a full history (not just
     * the latest) lets `getElementStates` derive the authored reveal set.
     */
    private readonly chartRevealHistory;
    /**
     * Each chart element's static build mode + `animateBackground` flag,
     * collected once from the timeline (authored constants, not playback
     * state). See `chart-reveal-descriptor`'s `collectChartBuildInfo`.
     */
    private readonly chartBuildInfo;
    /**
     * Cumulative (oldest-first) history of fired diagram-build steps per
     * element, mirroring {@link chartRevealHistory} for `p:bldDgm` per-node
     * builds. See `diagram-reveal-descriptor`'s `resolveDiagramRevealDescriptor`.
     */
    private readonly diagramRevealHistory;
    /**
     * Each diagram element's static build mode, collected once from the
     * timeline. See `diagram-reveal-descriptor`'s `collectDiagramBuildInfo`.
     */
    private readonly diagramBuildInfo;
    /**
     * Set of element IDs whose entrance animation has played.
     * These elements become visible.
     */
    private readonly revealedElements;
    /**
     * Set of element IDs whose exit animation has played.
     * These elements become hidden after animation.
     */
    private readonly exitedElements;
    /**
     * Tracks the current click-group index for each interactive sequence
     * (keyed by trigger shape ID).
     */
    private readonly interactiveGroupIndexes;
    /**
     * Tracks the current click-group index for each hover sequence
     * (keyed by trigger shape ID).
     */
    private readonly hoverGroupIndexes;
    /**
     * Wall-clock time (from the `nowMs` passed to `advance`) that the current
     * main-sequence click-group started, or `undefined` before the first
     * advance. Read by {@link shouldBlockNextAdvance} to honour `@concurrent`
     * / `@nextAc`.
     */
    private mainGroupStartedAtMs;
    /** Same as {@link mainGroupStartedAtMs}, one entry per interactive sequence. */
    private readonly interactiveGroupStartedAtMs;
    /** Same as {@link mainGroupStartedAtMs}, one entry per hover sequence. */
    private readonly hoverGroupStartedAtMs;
    /**
     * Per-step `@restart` runtime state (ECMA-376 S19.5.27), keyed by object
     * identity: the same {@link TimelineStep} object is reused across repeated
     * `advance`/`advanceInteractive`/`advanceHover` calls (it lives in the
     * precomputed {@link AnimationTimeline}), so identity is a stable key
     * without needing a synthetic id on the step itself.
     */
    private stepRestartState;
    /**
     * Tracks which element currently "holds" each `p:excl` group (exclGroupId
     * -> elementId). When a new exclusive step starts, any other element
     * holding the SAME group has its running animation stopped: ECMA-376
     * S19.5.24 CT_TLExclusiveTimeNode allows at most one child of an
     * exclusive container to play at a time.
     */
    private readonly exclusiveHolders;
    /**
     * Element ids currently running a `step.endsOnNextClick` loop ("Repeat
     * until next click"), mapped to the step that started it. See
     * {@link StepApplicationState.loopEndingOnNextClick} and
     * {@link freezeLoopsEndingOnNextClick}.
     */
    private readonly loopEndingOnNextClick;
    constructor(timeline: AnimationTimeline);
    /**
     * Build a TimelineEngine from a slide's native animations. `renderContext`
     * (see `animation-render-context.ts`) supplies the animated elements' real
     * geometry and the deck's theme colour map, when the caller built one.
     */
    static fromAnimations(nativeAnimations: ReadonlyArray<PptxNativeAnimation>, renderContext?: AnimationRenderContext, pixelateMosaic?: boolean): TimelineEngine;
    /** The underlying timeline data. */
    getTimeline(): AnimationTimeline;
    /** True if there are more click-groups to play. */
    hasMoreSteps(): boolean;
    /** Total number of click-groups. */
    get totalGroups(): number;
    /** Index of the current click-group (-1 = not started). */
    get currentGroup(): number;
    /**
     * Advance to the next click-group.
     *
     * Returns `null` only when genuinely exhausted (no groups at all, or
     * already at the last one) - every binding falls through to slide
     * navigation on `null`, which is correct there. When the currently-active
     * group's `@concurrent`/`@nextAc` (ECMA-376 S19.5.60) say this advance
     * should be swallowed instead (see {@link shouldBlockNextAdvance}), this
     * returns {@link EMPTY_CLICK_GROUP} - a truthy, no-op group - so the click
     * still reads as "consumed here" rather than "nothing left, leave the
     * slide". `nowMs` defaults to `Date.now()`; a caller passes it explicitly
     * to test the gating deterministically.
     */
    advance(nowMs?: number): TimelineClickGroup | null;
    /**
     * Freeze every currently-active `step.endsOnNextClick` loop ("Repeat until
     * next click") in place: appends ` paused` to its running CSS `animation`
     * shorthand, which stops the infinite iteration at whatever frame it is
     * currently on (the `animation-name`/duration/delay are unchanged, so the
     * browser preserves the animation's current position instead of
     * restarting it) rather than snapping back to the element's un-animated
     * base style. Only `advance()` (the main click sequence) calls this: see
     * `TimelineStep.endsOnNextClick`'s doc for why interactive/hover sequences
     * are a different mechanism and out of scope here.
     */
    private freezeLoopsEndingOnNextClick;
    /**
     * Shared "advance one click-group forward within a track" logic used by
     * {@link advance}, {@link advanceInteractive} and {@link advanceHover}: each
     * owns its own group list, current index, and start-time, but the gating
     * and index arithmetic are identical.
     *
     * `'blocked'` and `'exhausted'` are kept distinct (rather than both
     * collapsing to `null`) because the caller must react differently: a
     * blocked advance was consumed (return {@link EMPTY_CLICK_GROUP}, index
     * unchanged so a later call can genuinely advance), while an exhausted one
     * genuinely has nothing left (return `null`).
     */
    private advanceSequenceGroup;
    /**
     * Peek at the next click-group without advancing.
     * Returns the next group or `null` if no more groups remain.
     */
    peekNext(): TimelineClickGroup | null;
    /**
     * Check if the next click-group should auto-advance (play automatically
     * without requiring a click).
     */
    shouldAutoAdvance(): boolean;
    /**
     * Get the auto-advance delay for the next group (ms).
     * Returns 0 if the next group is not auto-advance or doesn't exist.
     */
    getAutoAdvanceDelay(): number;
    /**
     * Returns whether an element should be visible given the current
     * timeline state.
     *
     * - Elements without entrance animations: always visible.
     * - Elements with entrance animations: hidden until their entrance
     *   click-group has been reached.
     * - Elements with exit animations that have played: hidden.
     */
    isElementVisible(elementId: string): boolean;
    /**
     * Returns the CSS animation string for an element if one is currently
     * active, or `undefined`.
     */
    getElementAnimation(elementId: string): string | undefined;
    /**
     * Build a snapshot of the current animation state for all elements.
     * Returns a map: elementId → { visible, cssAnimation }.
     */
    getElementStates(elementIds: ReadonlyArray<string>, options?: ElementStatesOptions): Map<string, ElementAnimationState>;
    /**
     * Check whether a shape ID is a trigger for an interactive sequence.
     */
    hasInteractiveSequence(shapeId: string): boolean;
    /**
     * Get all shape IDs that are interactive sequence triggers.
     */
    getInteractiveTriggerShapeIds(): ReadonlySet<string>;
    /**
     * Check whether a shape ID is a trigger for a hover sequence.
     */
    hasHoverSequence(shapeId: string): boolean;
    /**
     * Get all shape IDs that are hover sequence triggers.
     */
    getHoverTriggerShapeIds(): ReadonlySet<string>;
    /**
     * Advance the interactive sequence for a given trigger shape.
     *
     * Returns `null` only when genuinely exhausted; a request swallowed by
     * `@concurrent`/`@nextAc` instead returns {@link EMPTY_CLICK_GROUP} (see
     * {@link advance}'s doc for why the distinction matters to a caller).
     */
    advanceInteractive(triggerShapeId: string, nowMs?: number): TimelineClickGroup | null;
    /**
     * Advance the hover sequence for a given trigger shape.
     *
     * Returns `null` only when genuinely exhausted; a request swallowed by
     * `@concurrent`/`@nextAc` instead returns {@link EMPTY_CLICK_GROUP} (see
     * {@link advance}'s doc for why the distinction matters to a caller).
     */
    advanceHover(triggerShapeId: string, nowMs?: number): TimelineClickGroup | null;
    /**
     * Reset the hover sequence for a given trigger shape so it can replay on
     * the next hover, UNLESS the sequence's most recently played group is still
     * active and its `@prevAc` (ECMA-376 S19.5.60) says not to back out of it
     * yet - see {@link shouldBlockReset}. `nowMs` defaults to `Date.now()`.
     */
    resetHover(triggerShapeId: string, nowMs?: number): void;
    /**
     * Jump to the END of the timeline: every click-group counted as played, every
     * entrance revealed and every exit applied, with no CSS animation attached so
     * nothing replays.
     *
     * This is what PowerPoint shows when you step BACKWARD onto a slide: it
     * appears with its builds already complete, and a further back press walks
     * them off again. Re-running the timeline from zero instead made a deck whose
     * opening build auto-starts restart its animation every time the presenter
     * stepped back onto it.
     */
    completeAll(): void;
    /**
     * Reset the engine to its initial state (no animations played).
     */
    reset(): void;
    /**
     * Apply a group's steps to the internal tracking state, honouring each
     * step's `@restart` (see {@link applyRestartGatedStep}), and return the
     * EFFECTIVE group: one whose `steps` omits any step a `@restart` block skipped.
     *
     * Every binding's playback loop (React's `applyAnimationGroupSteps` and its
     * Vue/Angular/Svelte/Vanilla equivalents) applies CSS and schedules cleanup
     * timers purely from the group `advance`/`advanceInteractive`/`advanceHover`
     * hand back, so a blocked step must never reach that list - otherwise a
     * binding would re-apply (and re-schedule cleanup for) an effect the deck
     * said must not restart, even though this engine's own bookkeeping already
     * refused it. When nothing was blocked (by far the common case, since most
     * decks never set `@restart`), the original `group` reference is returned
     * unchanged.
     */
    private applyGroupSteps;
}
//# sourceMappingURL=animation-timeline-engine.d.ts.map