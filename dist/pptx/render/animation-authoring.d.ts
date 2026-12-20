/**
 * `animation-authoring`  -  pure, immutable helpers for the editor's element
 * animation authoring UI (the Animations ribbon tab / animation panel).
 *
 * Animation data lives on the SLIDE (`PptxSlide.animations`), keyed by
 * `elementId`, NOT on the element itself. The authoring UI reads and emits the
 * entire slide-level `animations` array. Every function here returns a new
 * `PptxElementAnimation[]` without mutating its input, so they're trivially
 * unit-testable and safe to drive editor undo/redo from.
 *
 * Two families coexist here, both used across the bindings:
 *
 *  - **Granular field setters** (`setAnimationEntrance` / `setTrigger` /
 *    `setDuration` / … plus `reorderAnimationUp` / `removeAnimation`): the
 *    Angular authoring panel + React's `useAnimationHandlers` model. They
 *    upsert a single field on the element's entry, creating the entry with
 *    sensible defaults when absent and removing it when all three effect
 *    buckets become empty.
 *  - **Group preset apply/remove** (`applyAnimationPreset` /
 *    `removeElementAnimation`): the Vue ribbon model, a coarser
 *    "set one of entrance/emphasis/exit, keep the rest" upsert.
 *
 * The option *catalogs* here are intentionally **value-only** (preset id +
 * nothing else): the human label / icon / i18n key for each option is
 * framework-specific (React uses `react-icons` + label keys, Angular uses
 * Unicode arrow glyphs + plain labels), so each binding maps these ids to its
 * own display metadata.
 *
 * Pure: imports only `ooxml-core/pptx` types; no framework, no DOM.
 *
 * @module render/animation-authoring
 */
import type { PptxAnimationDirection, PptxAnimationPreset, PptxAnimationRepeatMode, PptxAnimationSequence, PptxAnimationTimingCurve, PptxAnimationTrigger, PptxElementAnimation } from 'ooxml-core/pptx';
export { ANIMATION_DIRECTION_LABEL_KEYS, DIRECTION_VALUES, DIRECTIONAL_PRESETS, directionValuesFor, directionValuesForPreset, effectiveDirection, } from './animation-direction-options.js';
/** One of the three animation buckets a preset can occupy on an element. */
export type AnimationGroup = 'entrance' | 'emphasis' | 'exit';
/** Entrance presets surfaced in the authoring UI (superset across bindings). */
export declare const ENTRANCE_PRESET_VALUES: readonly PptxAnimationPreset[];
/** Exit presets surfaced in the authoring UI. */
export declare const EXIT_PRESET_VALUES: readonly PptxAnimationPreset[];
/** Emphasis presets surfaced in the authoring UI. */
export declare const EMPHASIS_PRESET_VALUES: readonly PptxAnimationPreset[];
/**
 * Trigger option values for the trigger selector. `afterDelay` was
 * previously Vue-only (its own hand-rolled copy of this list was the only one
 * that included it) even though every binding already has an unconditional
 * "Delay (ms)" field (`PptxElementAnimation.delayMs`) and the write path
 * (`animation-write-mappings-motion.ts`) already handles it: react/angular/
 * svelte were simply missing an option their own model and UI could already
 * serve.
 */
export declare const TRIGGER_VALUES: readonly PptxAnimationTrigger[];
/**
 * Trigger options WITH their `pptx.animation.trigger.<value>` i18n key,
 * derived from {@link TRIGGER_VALUES}. Four of the five bindings hand-rolled
 * an identical (but incomplete, see {@link TRIGGER_VALUES}) `{ value,
 * labelKey }` array. This is the single list every binding's trigger
 * `<select>` should map to `<option>`s.
 */
export declare const TRIGGER_OPTIONS: ReadonlyArray<{
    value: PptxAnimationTrigger;
    labelKey: string;
}>;
/** Timing-curve option values. */
export declare const TIMING_CURVE_VALUES: readonly PptxAnimationTimingCurve[];
/** Repeat-mode option values (`'none'` means clear the field). */
export declare const REPEAT_MODE_VALUES: readonly ('none' | PptxAnimationRepeatMode)[];
/** Sequence option values for paragraph/word/letter builds. */
export declare const SEQUENCE_VALUES: readonly PptxAnimationSequence[];
export { animationFor, upsert } from 'ooxml-core/pptx';
/**
 * Returns the `PptxElementAnimation` for the given element id, or `undefined`
 * when none is present.
 */
/**
 * Returns `true` when the element has at least one active effect (entrance,
 * exit, emphasis, or a motion path) in the slide's animation list.
 *
 * The motion path counts because it is driven by the same entry's timing
 * fields: without it, a motion-path-only element would hide its own
 * duration / delay / trigger controls.
 */
export { hasAnimation } from 'ooxml-core/pptx';
/**
 * Returns `true` when the active animation entry has a preset that supports
 * direction picking (fly, crawl, wipe, peek, stretch); see
 * `animation-direction-options` for which directions each offers.
 */
export declare function showDirectionPicker(slideAnimations: readonly PptxElementAnimation[], elementId: string): boolean;
/**
 * Sets (or clears when `preset` is `'none'` or `undefined`) the **entrance**
 * preset for the element. Removes the animation entry when all three effect
 * kinds become empty.
 */
export declare function setAnimationEntrance(anims: readonly PptxElementAnimation[], elementId: string, preset: PptxAnimationPreset | 'none' | undefined): PptxElementAnimation[];
/**
 * Sets (or clears) the **exit** preset for the element. Removes the entry
 * when all three effect kinds become empty.
 */
export declare function setAnimationExit(anims: readonly PptxElementAnimation[], elementId: string, preset: PptxAnimationPreset | 'none' | undefined): PptxElementAnimation[];
/**
 * Sets (or clears) the **emphasis** preset for the element. Removes the entry
 * when all three effect kinds become empty.
 */
export declare function setAnimationEmphasis(anims: readonly PptxElementAnimation[], elementId: string, preset: PptxAnimationPreset | 'none' | undefined): PptxElementAnimation[];
/**
 * Sets the trigger for the element's animation. When switching away from
 * `onShapeClick`, the `triggerShapeId` field is cleared.
 */
export declare function setTrigger(anims: readonly PptxElementAnimation[], elementId: string, trigger: PptxAnimationTrigger): PptxElementAnimation[];
/**
 * The fields a trigger change sets on one animation entry. The trigger target
 * (the clicked shape, or the media element and its bookmark) only means
 * something for the trigger that chose it, so it is cleared unless the same
 * interactive trigger is picked again. For bindings that patch one entry.
 */
export declare function triggerChangePatch(current: PptxElementAnimation | undefined, trigger: PptxAnimationTrigger): Pick<PptxElementAnimation, 'trigger' | 'triggerShapeId' | 'triggerBookmark'>;
/**
 * Sets the trigger shape id for `onShapeClick` interactive sequences.
 * Pass `undefined` to clear.
 */
export declare function setTriggerShapeId(anims: readonly PptxElementAnimation[], elementId: string, triggerShapeId: string | undefined): PptxElementAnimation[];
/** Sets the animation duration (clamped to 100–10 000 ms). */
export declare function setDuration(anims: readonly PptxElementAnimation[], elementId: string, durationMs: number): PptxElementAnimation[];
/** Sets the animation delay (clamped to 0–10 000 ms). */
export declare function setDelay(anims: readonly PptxElementAnimation[], elementId: string, delayMs: number): PptxElementAnimation[];
/** Sets the timing curve for the animation. */
export declare function setTimingCurve(anims: readonly PptxElementAnimation[], elementId: string, timingCurve: PptxAnimationTimingCurve): PptxElementAnimation[];
/** Sets the direction for directional entrance/exit effects. */
export declare function setDirection(anims: readonly PptxElementAnimation[], elementId: string, direction: PptxAnimationDirection): PptxElementAnimation[];
/** Sets the sequence mode (asOne / byParagraph / byWord / byLetter). */
export declare function setSequence(anims: readonly PptxElementAnimation[], elementId: string, sequence: PptxAnimationSequence): PptxElementAnimation[];
/** Sets the repeat count (clamped to 1–100). */
export declare function setRepeatCount(anims: readonly PptxElementAnimation[], elementId: string, repeatCount: number): PptxElementAnimation[];
/** Sets or clears the repeat mode. Pass `'none'` or `undefined` to clear. */
export declare function setRepeatMode(anims: readonly PptxElementAnimation[], elementId: string, repeatMode: PptxAnimationRepeatMode | 'none' | undefined): PptxElementAnimation[];
/**
 * Removes the animation entry for `elementId` entirely and re-normalises
 * `order` so there are no gaps. Returns a copy when no entry exists.
 */
export declare function removeAnimation(anims: readonly PptxElementAnimation[], elementId: string): PptxElementAnimation[];
/**
 * Moves the animation for `elementId` one position earlier in the `order`
 * sequence. No-ops when already first.
 */
export declare function reorderAnimationUp(anims: readonly PptxElementAnimation[], elementId: string): PptxElementAnimation[];
/**
 * Moves the animation for `elementId` one position later in the `order`
 * sequence. No-ops when already last.
 */
export declare function reorderAnimationDown(anims: readonly PptxElementAnimation[], elementId: string): PptxElementAnimation[];
/**
 * Moves one animation entry to an arbitrary position and re-normalises
 * `order` on the result. This is the drag-and-drop / move-to-index
 * algorithm shared by every binding's animation timeline: sort by `order`,
 * splice the moved entry out of its source position, splice it into the
 * target position, then reassign `order` 0..n-1.
 *
 * `source` identifies the entry being moved, either as a resolved index into
 * the `order`-sorted sequence (row-index drag-and-drop, used by most
 * bindings) or as `{ elementId }` to resolve that position by id (the
 * Svelte ribbon tab drags by the element under the pointer rather than a
 * row index). `targetIndex` is always a resolved index into the sorted
 * sequence: a caller that only has a target elementId (also the Svelte
 * ribbon tab) resolves it with `animations.findIndex` first.
 *
 * Returns a sorted, re-indexed copy without moving anything when `source`
 * cannot be resolved, `targetIndex` is out of range, or the entry is
 * already at `targetIndex`.
 */
export declare function reorderAnimationTo(animations: readonly PptxElementAnimation[], source: number | {
    elementId: string;
}, targetIndex: number): PptxElementAnimation[];
/**
 * Return `animations` with `preset` applied to `elementId`'s `group` slot. If
 * the element already has an entry its `group` field is replaced; otherwise a
 * new entry is appended (500ms, on-click, ordered after the existing ones).
 *
 * Unlike {@link setAnimationEntrance} this never removes the entry and only
 * touches the targeted bucket  -  it is the simpler "ribbon button" model.
 */
export declare function applyAnimationPreset(animations: PptxElementAnimation[], elementId: string, group: AnimationGroup, preset: PptxAnimationPreset): PptxElementAnimation[];
/** Return `animations` without the entry for `elementId`. */
export declare function removeElementAnimation(animations: PptxElementAnimation[], elementId: string): PptxElementAnimation[];
/** One proportional bar in the horizontal animation timeline strip. */
export interface AnimationTimelineBar {
    elementId: string;
    leftPercent: number;
    widthPercent: number;
}
/**
 * Lays out the proportional timeline-strip bars for a slide's animations:
 * each bar's `leftPercent`/`widthPercent` express its delay/duration as a
 * percentage of the longest end time (`delayMs + durationMs`) across every
 * entry, so the strip always spans the full authored sequence.
 * `widthPercent` is floored to {@link MIN_TIMELINE_BAR_WIDTH_PERCENT} so a
 * very short duration stays visible. Returned in `order` order (matching the
 * reorderable list every binding renders beside the strip).
 */
export declare function buildAnimationTimelineBars(animations: readonly PptxElementAnimation[]): AnimationTimelineBar[];
//# sourceMappingURL=animation-authoring.d.ts.map