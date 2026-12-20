/**
 * Sort the flat list `morph-animation` generates into the channels of a plan:
 * container animations by half, the `<img>` crop channel, the outline,
 * custom-geometry and connector-strand channels (see {@link MorphTransitionPlan}).
 *
 * @module render/morph-plan-channels
 */
import type { generateFullMorphTransition } from './morph-animation.js';
/** The animations `morph-animation` generated for one transition. */
export type MorphGeneratedAnimations = ReturnType<typeof generateFullMorphTransition>;
/** The generated animations, partitioned by the channel a binding applies them on. */
export interface MorphAnimationChannels {
    /** Every `@keyframes` block, in generation order. */
    keyframes: string[];
    incomingAnimations: Map<string, string>;
    outgoingAnimations: Map<string, string>;
    incomingImageAnimations: Map<string, string>;
    outgoingImageAnimations: Map<string, string>;
    outlineAnimations: Map<string, string>;
    outlineStrandAnimations: Map<string, string[]>;
    customGeometryAnimations: Map<string, string>;
    lineAnimations: Map<string, string>;
}
/**
 * Partition `animations` into channels. `outgoingIds` is the id set of the
 * outgoing slide's (flattened) elements: partitioning on it, rather than on id
 * shape, keeps the id format an implementation detail of core.
 */
export declare function partitionMorphAnimations(animations: MorphGeneratedAnimations, outgoingIds: ReadonlySet<string>): MorphAnimationChannels;
//# sourceMappingURL=morph-plan-channels.d.ts.map