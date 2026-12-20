/**
 * `animation-timeline-builder` - `buildTimeline`, which turns a flat list of
 * native animations into an {@link AnimationTimeline} of click-groups (plus
 * interactive + hover sequences and the aggregated `@keyframes` CSS). Pure.
 *
 * The per-animation step-building loop bodies live in sibling modules (split
 * out to keep this file under the repo's file-size limit):
 * `animation-timeline-regular-step` (the main click-group pass),
 * `animation-timeline-step-effect` / `animation-timeline-step-scheduling`
 * (its effect-resolution and delay-scheduling sub-steps), and
 * `animation-timeline-sequence-builder` (interactive + hover sequences).
 *
 * @module render/animation-timeline-builder
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { AnimationRenderContext } from './animation-render-context.js';
import type { AnimationTimeline } from './animation-timeline-types.js';
/**
 * Build click-groups from a flat list of native animations.
 *
 * Grouping logic:
 * - An ``onClick`` animation starts a **new** click-group.
 * - A ``withPrevious`` animation is added to the **current** click-group
 *   and plays simultaneously with the previous step.
 * - An ``afterPrevious`` animation is added to the **current** click-group
 *   but delayed until the previous step completes.
 * - An ``afterDelay`` animation behaves like afterPrevious plus its
 *   triggerDelay.
 * - ``onHover`` animations are separated into hover sequences (like
 *   interactive sequences but triggered by mouse hover).
 * - The very first animation implicitly starts a click-group even when
 *   its trigger is withPrevious or afterPrevious (same as PowerPoint).
 *
 * Auto-advance: When an onClick group is immediately followed by
 * afterPrevious/withPrevious/afterDelay animations that would form
 * their own group (because no onClick precedes them), those groups
 * are marked with `autoAdvance: true` so the playback engine can
 * automatically advance through them without requiring a click.
 */
export declare function buildTimeline(nativeAnimations: ReadonlyArray<PptxNativeAnimation>, renderContext?: AnimationRenderContext, pixelateMosaic?: boolean): AnimationTimeline;
//# sourceMappingURL=animation-timeline-builder.d.ts.map