/**
 * `presentation-animation-controller`: a pure, framework-agnostic controller
 * that encapsulates the native-animation (`p:timing`) element playback a binding
 * needs while running a slide show, WITHOUT owning the clock or the DOM.
 *
 * It wraps a {@link TimelineEngine} built from a slide's `nativeAnimations`,
 * expanding staged text-build animations (by-paragraph / by-word / by-char) into
 * per-segment sub-animations first, and caches the derived per-slide data every
 * binding needs up front:
 *  - {@link keyframesCss}: the `@keyframes` blocks to inject once per slide.
 *  - {@link interactiveTriggerShapeIds} / {@link hoverTriggerShapeIds}: the shape
 *    ids that trigger an interactive / hover sequence (for cursor styling).
 *  - {@link elementIds}: every element id (plus text-build sub-element ids) to
 *    track state for.
 *
 * Contract for the binding (it owns the clock + DOM, the controller is pure):
 *  1. Build one controller per active slide with {@link fromSlide}.
 *  2. Inject {@link keyframesCss} once, style the {@link interactiveTriggerShapeIds}
 *     / {@link hoverTriggerShapeIds} shapes as clickable / hoverable.
 *  3. Seed element state with {@link computeStates}(), then advance a click-group
 *     on each click via {@link advance} (or {@link advanceInteractive} /
 *     {@link advanceHover}), applying the returned {@link TimelineClickGroup}'s
 *     steps (visibility, CSS animation, sound, media command) itself.
 *  4. Auto-advance chains via {@link peekNext} / {@link shouldAutoAdvance} /
 *     {@link getAutoAdvanceDelay}.
 *  5. For a staged chart / SmartArt build, {@link collectBuildStepIds} on the just
 *     -played group tells the binding whether to run a requestAnimationFrame loop
 *     that re-reads {@link computeStatesFor}(buildIds, { elapsedMs }) as the clock
 *     advances and merges each `build` descriptor onto the element states.
 *
 * Pure: NO DOM, NO requestAnimationFrame, NO timers. The binding drives the clock
 * and applies the resulting {@link ElementAnimationState}s to its view layer.
 *
 * @module render/presentation-animation-controller
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { ElementStatesOptions } from './animation-timeline-engine.js';
import type { ElementAnimationState, TimelineClickGroup } from './animation-timeline-types.js';
/**
 * Options accepted by {@link PresentationAnimationController.computeStates} and
 * {@link PresentationAnimationController.computeStatesFor}. Re-exported alias of
 * the engine's {@link ElementStatesOptions} (carries the staged-build
 * `elapsedMs`), so a binding imports it from the controller.
 */
export type PresentationStatesOptions = ElementStatesOptions;
/**
 * Optional context {@link PresentationAnimationController.fromSlide} threads
 * into the timeline builder so it can resolve a `p:anim` formula that needs
 * the animated shape's REAL box (e.g. Grow And Turn's `-#ppt_w/2` fly-in) and
 * a scheme-colour (`a:schemeClr`) stop in a `p:animClr` / colour ramp. Both
 * fields are independently optional: a binding with only the slide's canvas
 * size (no theme yet loaded) still gets geometry-formula resolution, and vice
 * versa. Omitting the options object entirely keeps the previous behaviour
 * (self-only formula resolution, scheme colours falling back), so this is a
 * strictly additive, non-breaking change to `fromSlide`'s signature.
 */
export interface PresentationAnimationControllerOptions {
    /** The slide canvas width, in the SAME px unit `PptxElement.x/width` are authored in. */
    slideWidthPx?: number;
    /** The slide canvas height, in the SAME px unit `PptxElement.y/height` are authored in. */
    slideHeightPx?: number;
    /** The deck's resolved theme colour map (`PptxData.themeColorMap`). */
    themeColorMap?: Readonly<Record<string, string>>;
    /**
     * Opt-in override for `p:animEffect/@filter="pixelate"`: `true` plays the
     * blocky mosaic reveal this renderer can build; omitted or `false` (the
     * default, matching PowerPoint's own behaviour) snaps the element to its
     * end state instead. Mirrors `ViewerAdvancedOptions.pixelateMosaicAnimation`
     * (`packages/shared/src/render/options/viewer-options.ts`) - a binding
     * reads that store and passes its value straight through here. See
     * `resolveFilterEffect`'s doc in `animation-filter-effects.ts`.
     */
    pixelateMosaic?: boolean;
}
/**
 * Framework-agnostic native-animation playback controller for a single slide.
 * See the module header for the binding contract.
 */
export declare class PresentationAnimationController {
    private readonly engine;
    private readonly keyframes;
    private readonly interactiveIds;
    private readonly hoverIds;
    private readonly ids;
    private constructor();
    /**
     * Build a controller from a slide. Expands staged text-build animations into
     * per-segment sub-animations before constructing the {@link TimelineEngine},
     * then caches the keyframes CSS, trigger-shape id sets, and the full element
     * id list (base element ids + text-build sub-element ids) to track.
     */
    static fromSlide(slide: PptxSlide, options?: PresentationAnimationControllerOptions): PresentationAnimationController;
    /** The `@keyframes` CSS blocks a binding injects once per slide. */
    get keyframesCss(): string;
    /** Shape ids that trigger an interactive (`onShapeClick`) sequence. */
    get interactiveTriggerShapeIds(): ReadonlySet<string>;
    /** Shape ids that trigger a hover (`onHover`) sequence. */
    get hoverTriggerShapeIds(): ReadonlySet<string>;
    /** Every element id (plus text-build sub-element ids) tracked for state. */
    get elementIds(): readonly string[];
    /** True when more click-groups remain to play. */
    hasMoreSteps(): boolean;
    /**
     * Advance to the next click-group; `null` when none remain, or when the
     * active group's `@concurrent`/`@nextAc` (ECMA-376 S19.5.60) swallow this
     * request instead. `nowMs` defaults to `Date.now()`.
     */
    advance(nowMs?: number): TimelineClickGroup | null;
    /** Peek at the next click-group without advancing. */
    peekNext(): TimelineClickGroup | null;
    /** True when the next click-group should auto-play without a click. */
    shouldAutoAdvance(): boolean;
    /** Auto-advance delay (ms) for the next group; 0 when not applicable. */
    getAutoAdvanceDelay(): number;
    /** Reset all playback state to the slide's initial (nothing played). */
    reset(): void;
    /**
     * Seed the slide as fully built: every group counted as played, nothing
     * animating. Bindings use it when the presenter steps BACKWARD onto a slide,
     * which PowerPoint shows with its builds already complete.
     */
    completeAll(): void;
    /** True when `shapeId` triggers an interactive sequence. */
    hasInteractiveSequence(shapeId: string): boolean;
    /**
     * Advance the interactive sequence for `shapeId`; `null` when exhausted or
     * swallowed by `@concurrent`/`@nextAc` (see {@link advance}).
     */
    advanceInteractive(shapeId: string, nowMs?: number): TimelineClickGroup | null;
    /** True when `shapeId` triggers a hover sequence. */
    hasHoverSequence(shapeId: string): boolean;
    /**
     * Advance the hover sequence for `shapeId`; `null` when exhausted or
     * swallowed by `@concurrent`/`@nextAc` (see {@link advance}).
     */
    advanceHover(shapeId: string, nowMs?: number): TimelineClickGroup | null;
    /**
     * Reset the hover sequence for `shapeId` so the next hover replays it,
     * unless its `@prevAc` says to defer the reset while still active (see
     * `shouldBlockReset` in `animation-sequence-gating`). `nowMs` defaults to
     * `Date.now()`.
     */
    resetHover(shapeId: string, nowMs?: number): void;
    /**
     * Snapshot the current animation state for every tracked element id.
     * Pass `{ elapsedMs }` to project staged-build `progress` at that playback
     * time (see the module header's build-reveal contract).
     */
    computeStates(options?: PresentationStatesOptions): Map<string, ElementAnimationState>;
    /**
     * Snapshot the animation state for a specific subset of element ids. Used by
     * a binding's staged-build requestAnimationFrame loop to re-read only the
     * build elements' `build` descriptor at the current `elapsedMs`.
     */
    computeStatesFor(elementIds: readonly string[], options?: PresentationStatesOptions): Map<string, ElementAnimationState>;
    /**
     * Element ids of the steps in a click-group that reveal a staged chart /
     * SmartArt build (`p:bldChart` / `p:bldDgm`). A non-empty result tells a
     * binding the group needs a requestAnimationFrame reveal loop; an empty result
     * means ordinary discrete click-advance is enough.
     */
    static collectBuildStepIds(group: TimelineClickGroup): string[];
}
//# sourceMappingURL=presentation-animation-controller.d.ts.map