/**
 * `animation-timeline-sequence-builder` - builds interactive
 * (`onShapeClick`) and hover (`onHover`) click-group sequences. Split out of
 * `animation-timeline-builder` to keep that module under the file-size
 * limit. Pure extraction: no logic changed, only relocated.
 *
 * @module render/animation-timeline-sequence-builder
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { AnimationRenderContext } from './animation-render-context.js';
import type { EffectName, TimelineClickGroup } from './animation-timeline-types.js';
/**
 * Count how many dynamic UIDs the interactive sequence builder would consume.
 * This is used to give the hover sequence builder non-overlapping UIDs.
 */
export declare function countDynamicUids(interactiveAnims: Map<string, PptxNativeAnimation[]>): number;
/**
 * Build sequence-based click-groups (used for both interactive and hover).
 */
export declare function buildSequenceGroups(animsByKey: Map<string, PptxNativeAnimation[]>, entranceIds: Set<string>, neededKeyframes: Set<EffectName>, dynamicBlocks: string[], startUid: number, renderContext?: AnimationRenderContext, pixelateMosaic?: boolean): Map<string, TimelineClickGroup[]>;
/**
 * Build hover sequences from onHover animations.
 * Hover animations are grouped by their target element ID (the element
 * that the animation applies to). The hover trigger is the element itself
 * unless a triggerShapeId is specified.
 */
export declare function buildHoverSequences(hoverAnims: PptxNativeAnimation[], entranceIds: Set<string>, neededKeyframes: Set<EffectName>, dynamicBlocks: string[], startUid: number, renderContext?: AnimationRenderContext, pixelateMosaic?: boolean): {
    hoverSequences: Map<string, TimelineClickGroup[]>;
    nextUid: number;
};
//# sourceMappingURL=animation-timeline-sequence-builder.d.ts.map