/**
 * `animation-playback-seek`: PowerPoint's `p:seq/@nextAc="seek"` behaviour
 * (ECMA-376 S19.5.60) for the main click sequence of a running slide show.
 *
 * A presenter click that lands while the previous click-group is still
 * mid-flight must fast-forward THAT group to its authored end state, not start
 * the next group on top of it: the running CSS / Web Animations are finished in
 * place, every pending cleanup timer and the staged-build RAF are cancelled,
 * and each step is written to the exact state its own cleanup timer would have
 * reached. Only once the group is settled (or its duration has elapsed) does a
 * click advance the sequence.
 *
 * This used to live only in the React binding
 * (`presentation-mode/animation-helpers.ts`); Vue / Angular / Svelte / Vanilla
 * advanced immediately regardless of `seqNextAction`, so a second click during
 * a build silently skipped a step there. {@link advanceMainSequence} is the one
 * entry point every binding now routes its "next click" through, so the branch
 * cannot drift again.
 *
 * Companion to `animation-playback-engine` (kept separate for that file's line
 * budget). `animation-sequence-gating` handles the OTHER two `@nextAc` tokens
 * inside the pure `TimelineEngine`; `"seek"` needs the DOM and the host's
 * timers, so it lives here in the DOM-glue layer instead.
 *
 * @module render/animation-playback-seek
 */
import type { PlaybackAnimationController, PlaybackContext, StatesSetter } from './animation-playback-engine.js';
import type { ElementAnimationState, TimelineClickGroup } from './animation-timeline-types.js';
/**
 * The click-group most recently started by a presenter click, plus the
 * wall-clock instant (`performance.now()` domain) at which its authored
 * duration runs out. Owned by the binding (a ref / field / closure variable)
 * and mutated in place by the helpers below.
 */
export interface ActiveAnimationGroup {
    group: TimelineClickGroup | null;
    endAtMs: number;
}
/** A fresh, empty tracker (no group in flight). */
export declare function createActiveAnimationGroup(): ActiveAnimationGroup;
/** Record `group` as the in-flight click-group, ending `totalDurationMs` from `nowMs`. */
export declare function markAnimationGroupActive(active: ActiveAnimationGroup, group: TimelineClickGroup, nowMs?: number): void;
/** Forget the in-flight click-group (slide change, seek completed, teardown). */
export declare function clearActiveAnimationGroup(active: ActiveAnimationGroup): void;
/**
 * Whether a second presentation advance should seek the active group to its
 * authored end instead of starting the next group immediately.
 */
export declare function shouldSeekAnimationGroup(group: TimelineClickGroup | null, endAtMs: number, nowMs: number): group is TimelineClickGroup;
/**
 * Finish the browser animations that belong to one timeline group.
 *
 * Presentation mode can render three independently animated DOM surfaces:
 * whole elements, text-build spans, and the background-only paint layer used
 * by `p:bg`. Match each surface by its timeline element id and leave unrelated
 * animations on the page untouched. Returns the number of animations finished.
 */
export declare function finishDomAnimationsForGroup(group: TimelineClickGroup, root?: ParentNode): number;
/**
 * Fold a rapidly-seeked group into the same end state its normal cleanup
 * timers would reach. `completedStates` carries progress 1 for staged chart
 * and SmartArt builds.
 */
export declare function finishAnimationGroupSteps(group: TimelineClickGroup, setStates: StatesSetter, completedStates?: ReadonlyMap<string, ElementAnimationState>): void;
/**
 * {@link PlaybackAnimationController} plus the exhaustion probe the click path
 * needs. A real `PresentationAnimationController` satisfies this structurally.
 */
export interface SeekableAnimationController extends PlaybackAnimationController {
    hasMoreSteps(): boolean;
}
/**
 * Cancel every pending step / auto-advance timer and the staged-build RAF held
 * in `ctx`, in place (so a `ctx` built once stays valid), and forget the
 * in-flight click-group when a tracker is supplied. Every binding's "clear
 * timers" path should route through this so a slide change also drops the
 * seek target: a stale group from the previous slide must never be seeked.
 */
export declare function clearPlaybackTimers(ctx: PlaybackContext, active?: ActiveAnimationGroup): void;
/**
 * Handle one presenter "next" click against the main sequence.
 *
 * - If the previously clicked group is authored `nextAc="seek"` and is still
 *   inside its duration window, fast-forward it (DOM animations, timers,
 *   states) and re-arm the auto-advance chain; the sequence position does NOT
 *   move, so the following click starts the next group.
 * - Otherwise advance the controller, play the returned group, and remember it
 *   as the new seek target.
 *
 * Returns `true` when the click was consumed by this slide's animations and
 * `false` when the sequence is exhausted (or there is no controller), so the
 * caller can fall through to slide navigation. Callers gate on their own
 * "animations enabled" switch before calling.
 */
export declare function advanceMainSequence(controller: SeekableAnimationController | null, ctx: PlaybackContext, active: ActiveAnimationGroup, nowMs?: number): boolean;
//# sourceMappingURL=animation-playback-seek.d.ts.map