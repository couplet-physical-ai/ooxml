import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { AnimationStep, EffectName, TimelineStep, TimelineClickGroup } from './animation-timeline-types.js';
export declare function cssKeyframeName(effect: EffectName | string): string;
export declare function defaultDuration(presetClass: PptxNativeAnimation['presetClass']): number;
export declare function fillModeForClass(presetClass: PptxNativeAnimation['presetClass']): AnimationStep['fillMode'];
export declare function finalizeClickGroup(steps: TimelineStep[], options?: {
    autoAdvance?: boolean;
    autoAdvanceDelayMs?: number;
}): TimelineClickGroup;
//# sourceMappingURL=animation-timeline-group-helpers.d.ts.map