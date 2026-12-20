/**
 * `animation-after-effect`: playback for the "after animation" end-state
 * behaviour (`PptxElementAnimation.afterAnimation` / `afterAnimationColor`):
 * dim-to-color, hide-after-animation, and hide-on-next-click.
 *
 * `ooxml-core/pptx`'s native-timing parser (`native-animation-after-effect.ts`)
 * already decodes PowerPoint's genuine `p:subTnLst` after-effect shape onto
 * `PptxNativeAnimation.afterAnimationAction` / `afterAnimationColor`, so a
 * real-world deck's build is visible before this module runs. What
 * {@link applyAfterAnimationFromEditorList} adds is precedence: it OVERRIDES
 * that native value from the editor's per-element animation list (the model
 * the animation panel writes `afterAnimation` into) whenever that list has an
 * entry, so an edit made through this app's own UI always wins over whatever
 * was on disk. Both lists are already keyed by the same `element.id` after
 * `reconcileAnimationTargets` runs at load time.
 *
 * @module render/animation-after-effect
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { TimelineClickGroup } from './animation-timeline-types.js';
/**
 * Merge each element's `afterAnimation` / `afterAnimationColor` from the
 * editor animation list onto its matching native animation(s), so the
 * timeline builder can act on it. Exit effects are skipped: PowerPoint's
 * after-animation behaviour describes what happens once an entrance or
 * emphasis effect finishes, not an exit (which already ends by hiding).
 */
export { applyAfterAnimationFromEditorList } from 'ooxml-core/pptx';
/**
 * Build a single-ended `@keyframes` block that recolors an element's text
 * to `color` and holds it. Deliberately has only a `100%` stop: a CSS
 * animation with no `0%` stop interpolates from the element's own current
 * computed style, which is exactly "dim FROM whatever it looked like" without
 * needing to know that color up front.
 */
export declare function buildAfterAnimationDimKeyframes(color: string, keyframeName: string): string;
/**
 * Append a near-instant, permanently-held dim animation to a step's CSS
 * animation shorthand, timed to start the moment the step's own effect ends.
 * CSS's `animation` property accepts a comma-separated list, so this plays
 * alongside the step's main effect without disturbing it.
 */
export declare function appendDimAnimation(cssAnimation: string, keyframeName: string, startDelayMs: number): string;
/** Per-step fields {@link resolveAfterAnimationStepFields} resolves. */
export interface AfterAnimationStepFields {
    /** The step's CSS animation shorthand, possibly with a dim keyframe appended. */
    cssAnimation: string;
    /** See {@link import('./animation-timeline-types').TimelineStep.holdEndState}. */
    holdEndState: boolean;
    /** See {@link import('./animation-timeline-types').TimelineStep.hideAfterEffect}. */
    hideAfterEffect?: boolean;
    /** See {@link import('./animation-timeline-types').TimelineStep.pendingHideOnNextClick}. */
    pendingHideOnNextClick?: boolean;
    /** See {@link import('./animation-timeline-types').TimelineStep.pendingDimOnNextClick}. */
    pendingDimOnNextClick?: string;
    /** A `@keyframes` block to append to the timeline's dynamic CSS, when `afterAnimationAction` is `dimToColor`. */
    dimKeyframeBlock?: string;
}
/**
 * Resolve a step's "after animation" end-state fields from its merged
 * `afterAnimationAction` (see {@link applyAfterAnimationFromEditorList}),
 * folding them onto the step's already-computed `cssAnimation` and
 * `@fill`-derived `holdEndState`. Shared by both the main click-group loop
 * and the interactive/hover sequence builder in `animation-timeline-builder`,
 * so an "after animation" behaviour authored on an `onShapeClick` /
 * `onHover`-triggered effect is honoured exactly like a main-sequence one.
 */
export declare function resolveAfterAnimationStepFields(anim: Pick<PptxNativeAnimation, 'afterAnimationAction' | 'afterAnimationColor' | 'afterAnimationColorRef'>, cssAnimation: string, baseHoldEndState: boolean, dimStartDelayMs: number, dimKeyframeName: string, themeColorMap?: Readonly<Record<string, string>>): AfterAnimationStepFields;
/**
 * Walk a list of click-groups and, for every step carrying a pending
 * "hide on next click" or "dim on next click" marker, splice a synthetic
 * step into the NEXT group (or the end of the current one, if it is the last
 * group) so the element hides, or dims, the next time the viewer advances.
 *
 * The dim step keeps `presetClass: 'emph'` (unlike the hide step's `'exit'`):
 * the element must stay visible, only recoloured, so nothing here should make
 * a visibility-gating renderer treat it as hidden.
 *
 * Mutates and returns the same array.
 */
export declare function injectHideOnNextClickSteps(groups: TimelineClickGroup[]): TimelineClickGroup[];
//# sourceMappingURL=animation-after-effect.d.ts.map