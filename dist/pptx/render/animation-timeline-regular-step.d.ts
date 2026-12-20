/**
 * `animation-timeline-regular-step` - the per-animation step-building loop
 * body used by `animation-timeline-builder`'s main (non-interactive,
 * non-hover) click-group pass. Split out of `animation-timeline-builder` to
 * keep that module under the file-size limit; behaviour is unchanged, this
 * is the same loop body threaded through an explicit mutable state bag
 * instead of closure-captured locals, with the effect-resolution and
 * scheduling sub-steps further split into `animation-timeline-step-effect`
 * and `animation-timeline-step-scheduling`.
 *
 * @module render/animation-timeline-regular-step
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { AnimationRenderContext } from './animation-render-context.js';
import type { EffectName, TimelineStep, TimelineClickGroup } from './animation-timeline-types.js';
/** Mutable state threaded through the main click-group building loop. */
export interface RegularBuildState {
    clickGroups: TimelineClickGroup[];
    entranceIds: Set<string>;
    neededKeyframes: Set<EffectName>;
    dynamicBlocks: string[];
    dynamicUid: number;
    currentGroup: TimelineStep[];
    currentGroupLastParallelIndex: number | undefined;
    /** Whether the current group was started by an onClick trigger. */
    currentGroupIsClick: boolean;
    /**
     * Whether the current group's OOXML click step begins on slide entry rather
     * than on a click (`groupAutoStart` from the parse layer).
     */
    currentGroupAutoStart: boolean;
    /**
     * Effect-wrapper (`p:par`) index of the sub-group being filled, and the time
     * that wrapper starts relative to the click group. Siblings of one wrapper all
     * measure their delay from `subGroupStartMs`; a new wrapper chains off the
     * previous step instead.
     */
    subGroupIndex: number | undefined;
    subGroupStartMs: number;
    /**
     * Maps each effect's own `p:cTn/@_id` (`PptxNativeAnimation.nodeId`) to the
     * {@link TimelineStep} built for it, so a LATER effect whose `p:cond/@_tn`
     * (`dependsOnTimeNodeId`) names an EARLIER, non-adjacent node can schedule
     * off that node's real computed end time instead of assuming it is always
     * the positionally-previous step (ECMA-376 S19.5.28 CT_TLTimeCondition; see
     * `animation-advanced-triggers`).
     */
    stepsByNodeId: Map<number, TimelineStep>;
}
/** Create a fresh {@link RegularBuildState} for the main click-group pass. */
export declare function createRegularBuildState(): RegularBuildState;
/**
 * Expand an animation with `iterate` configuration into multiple
 * staggered sub-animations. Each sub-element gets a slightly delayed copy.
 *
 * - `iterate.type === "lt"` (letter): creates per-character animations
 * - `iterate.type === "wd"` (word): creates per-word animations
 * - `iterate.type === "el"` (element): no expansion needed
 *
 * The iterate timing interval (`tmPct` or `tmAbs`) controls the stagger
 * delay between consecutive sub-elements.
 */
export declare function expandIterateAnimation(anim: PptxNativeAnimation): PptxNativeAnimation[];
/**
 * Process one native animation into the main click-group timeline, mutating
 * `state` in place (pushing finished click-groups, growing the current one,
 * and accumulating keyframe/dynamic-CSS bookkeeping).
 *
 * See `buildTimeline`'s module doc for the grouping rules this implements.
 */
export declare function processRegularAnimation(state: RegularBuildState, anim: PptxNativeAnimation, renderContext: AnimationRenderContext | undefined, pixelateMosaic?: boolean): void;
export { finalizeClickGroup } from './animation-timeline-helpers.js';
//# sourceMappingURL=animation-timeline-regular-step.d.ts.map