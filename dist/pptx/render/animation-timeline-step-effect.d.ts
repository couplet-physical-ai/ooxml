/**
 * `animation-timeline-step-effect` - resolves which static effect / dynamic
 * keyframe / media command a single native animation maps to, plus the
 * dynamic-uid bookkeeping that goes with it. Split out of
 * `animation-timeline-regular-step` (itself split out of
 * `animation-timeline-builder`) to keep these modules under the file-size
 * limit. Pure extraction: no logic changed, only relocated and threaded
 * through an explicit return value instead of closure-captured locals.
 *
 * @module render/animation-timeline-step-effect
 */
import type { PptxNativeAnimation, PptxOpacitySet } from 'ooxml-core/pptx';
import type { AnimationRenderContext } from './animation-render-context.js';
import type { EffectName } from './animation-timeline-types.js';
/** Result of resolving one step's effect / dynamic keyframe / command kind. */
export interface StepEffectResolution {
    opacitySet?: PptxOpacitySet;
    /** Static effect name to add to the timeline's needed-keyframes set, if any. */
    effect: EffectName | undefined;
    /** CSS `@keyframes` name for this step (blank for a command step). */
    keyframe: string;
    /** Whether this step carries a `p:cmd` media command instead of a visual effect. */
    isCommand: boolean;
    /** Whether a `p:tavLst` colour ramp (not `p:animClr`) resolved this step. */
    tavColorApplied: boolean;
    /** Dynamic `@keyframes` CSS block to append, if a dynamic keyframe was built. */
    dynamicCss: string | undefined;
    /** The dynamic-uid counter value after this step consumed however many it needed. */
    nextDynamicUid: number;
    /** True when this animation maps to nothing at all and must be skipped (`continue`). */
    skip: boolean;
    /**
     * CSS easing the step must use instead of its accel/decel easing, when the
     * keyframes already bake the effect's time warp in (see
     * `animation-behavior-keyframes`).
     */
    easing?: string;
}
/**
 * Resolve a single native animation's effect / dynamic keyframe / command
 * kind. See `animation-timeline-builder`'s module doc for the overall
 * click-group grouping this feeds into.
 */
export declare function resolveStepEffect(singleAnim: PptxNativeAnimation, renderContext: AnimationRenderContext | undefined, dynamicUidStart: number, includeDirectional?: boolean, pixelateMosaic?: boolean): StepEffectResolution;
//# sourceMappingURL=animation-timeline-step-effect.d.ts.map