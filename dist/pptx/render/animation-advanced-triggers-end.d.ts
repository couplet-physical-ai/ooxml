/**
 * `animation-advanced-triggers-end`: the `p:endCondLst` half of
 * `animation-advanced-triggers`, split out to keep that module under the
 * repo's 300-line file-size convention. See `animation-advanced-triggers` for
 * the full module doc (start-condition resolution, `TIMENODE_EVENTS`,
 * `CLICK_EVENTS`).
 *
 * @module render/animation-advanced-triggers-end
 */
import type { PptxNativeAnimation, AnimationCondition } from 'ooxml-core/pptx';
/**
 * Effective interpretation of a node's `endCondLst`. Used mainly for hover
 * (mouse-out reverses) and for nodes that persist until a click / node end.
 */
export interface EffectiveEndCondition {
    /** True when a mouse-out ends (reverses) the node. */
    endsOnMouseOut: boolean;
    /** True when a click ends the node. */
    endsOnClick: boolean;
    /** Click target shape that ends the node, if specified. */
    clickTargetShapeId?: string;
    /** Time node whose end ends this node, if specified. */
    endsWithTimeNodeId?: number;
    /** Fixed end delay (ms), when the node ends after a finite delay. */
    delayMs?: number;
    /** True when the end is "indefinite" (never auto-ends). */
    indefinite: boolean;
}
/** Collapse a node's `endConditions` OR-set into a playback-ready summary. */
export declare function resolveEffectiveEndCondition(conditions: ReadonlyArray<AnimationCondition> | undefined): EffectiveEndCondition | undefined;
/** Resolve the effective end condition for a parsed native animation. */
export declare function resolveAnimationEnd(anim: PptxNativeAnimation): EffectiveEndCondition | undefined;
//# sourceMappingURL=animation-advanced-triggers-end.d.ts.map