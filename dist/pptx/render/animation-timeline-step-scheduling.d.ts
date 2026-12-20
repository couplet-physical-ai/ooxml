/**
 * `animation-timeline-step-scheduling` - click-group start/flush decisions
 * and delay-ms computation for a single step in the main (non-interactive,
 * non-hover) timeline pass. Split out of `animation-timeline-regular-step`
 * (itself split out of `animation-timeline-builder`) to keep these modules
 * under the file-size limit. Pure extraction: no logic changed, only
 * relocated.
 *
 * @module render/animation-timeline-step-scheduling
 */
import type { PptxNativeAnimation, PptxAnimationTrigger } from 'ooxml-core/pptx';
import type { EffectiveStartCondition } from './animation-advanced-triggers.js';
import type { RegularBuildState } from './animation-timeline-regular-step.js';
/**
 * Decide whether `singleAnim` starts a new click-group (flushing the
 * current one first), track entrance-element visibility, and compute the
 * step's `delayMs` relative to the start of its click-group. Mutates
 * `state`'s group/sub-group bookkeeping in place; returns the computed
 * `delayMs`.
 */
export declare function scheduleRegularStep(state: RegularBuildState, singleAnim: PptxNativeAnimation, effective: EffectiveStartCondition, trigger: PptxAnimationTrigger, animDelay: number, triggerDelay: number, presetClass: PptxNativeAnimation['presetClass'] | 'emph', elementId: string): number;
//# sourceMappingURL=animation-timeline-step-scheduling.d.ts.map