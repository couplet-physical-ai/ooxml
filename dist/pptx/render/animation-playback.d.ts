/**
 * `animation-playback`  -  pure click-stepped playback math for the editor's
 * element-animation preset model.
 *
 * A slide carries an ordered list of {@link PptxElementAnimation}s. PowerPoint
 * groups them into "click groups": an animation triggered `onClick` /
 * `onShapeClick` / `onHover` starts a new group, while `withPrevious` /
 * `afterPrevious` / `afterDelay` animations fold into the group that precedes
 * them (running together or sequentially within that group). Advancing the
 * presentation one step reveals one more click group.
 *
 * This module derives, for a given step:
 *  - {@link revealedElementStyles}: the resolved CSS for every animation in the
 *    revealed groups (with correct cumulative delays for sequential
 *    `afterPrevious` chains); and
 *  - {@link pendingElementStyles}: the hidden styles for entrances in
 *    not-yet-revealed groups, so the host can pre-seed them without a flash.
 *
 * Pure: only the preset → CSS mapping is delegated to {@link resolveAnimationCss}
 * / {@link initialHiddenStyle} from {@link module:render/animation-css}. No
 * framework, no DOM, no RAF  -  the reactive hook / stateful service / RAF loop
 * stays in each binding.
 *
 * @module render/animation-playback
 */
import type { PptxElementAnimation } from 'ooxml-core/pptx';
/** Minimal CSS-properties shape: kebab-case property → value. */
export type CSSProperties = Record<string, string>;
/** A single click-triggered group of animations that play as one step. */
export interface AnimationClickGroup {
    /** Animations belonging to this group, in document order. */
    animations: PptxElementAnimation[];
}
/**
 * Splits an ordered animation list into click groups. The first animation
 * always begins a group even if it isn't explicitly `onClick` (PowerPoint shows
 * the first build on the first advance). Subsequent `withPrevious` /
 * `afterPrevious` animations attach to the group in progress.
 */
export declare function buildClickGroups(animations: readonly PptxElementAnimation[]): AnimationClickGroup[];
/**
 * Builds the click groups that are effective for a running slide show.
 * `showWithAnimation=false` is the presentation-level switch from `p:showPr`:
 * no entrance should be hidden and an advance should move directly to the next
 * slide, regardless of animation records stored on that slide.
 */
export declare function buildPresentationClickGroups(animations: readonly PptxElementAnimation[], showWithAnimation: boolean | undefined): AnimationClickGroup[];
/** Clamp a step into `[0, count]`. */
export declare function clampStep(value: number, count: number): number;
/**
 * Reveal the next click group. Returns the next step, clamped to `count`.
 * Equivalent to `clampStep(step + 1, count)`.
 */
export declare function advanceStep(step: number, count: number): number;
/** Parse the numeric ms duration out of a resolved style's `animation-duration`. */
export declare function durationOf(style: CSSProperties): number;
/**
 * Resolve the CSS for every animation in the revealed groups (the first `step`
 * groups). Within a group, `afterPrevious` animations are pushed back by the
 * accumulated duration of the preceding animations so sequential chains play in
 * order; `withPrevious` shares the running delay. The last write for an element
 * id wins (a later emphasis/exit overrides an earlier entrance), matching how a
 * single CSS `animation` shorthand can only hold one running effect.
 */
export declare function revealedElementStyles(groups: readonly AnimationClickGroup[], step: number): Map<string, CSSProperties>;
/**
 * Elements with a pending entrance (in a not-yet-revealed group, i.e. groups at
 * or beyond `step`) that should be hidden until their group plays. An element
 * an already-revealed group made visible is never re-hidden.
 */
export declare function pendingElementStyles(groups: readonly AnimationClickGroup[], step: number): Map<string, CSSProperties>;
//# sourceMappingURL=animation-playback.d.ts.map