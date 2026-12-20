/**
 * Which incoming shapes the overlay paints above the ghosts instead of leaving
 * them on the live stage (see {@link MorphTransitionPlan.overlayIncomingElements}).
 *
 * @module render/morph-plan-lift
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphTextMeasure } from './morph-text-frame.js';
import type { MorphMode, MorphPair } from './morph-types.js';
/** Everything {@link resolveMorphLiftedIds} reads about the transition. */
export interface MorphLiftInput {
    readonly mode: MorphMode;
    readonly measureText: MorphTextMeasure | undefined;
    /** Every matched pair. */
    readonly pairs: readonly MorphPair[];
    /** The pairs not carried piece by piece. */
    readonly wholePairs: readonly MorphPair[];
    readonly ghostIds: ReadonlySet<string>;
    readonly flattenedOutgoing: readonly PptxElement[];
    readonly flattenedIncoming: readonly PptxElement[];
    /** Incoming ids of the pairs carried piece by piece. */
    readonly pieceToIds: ReadonlySet<string>;
    /** Incoming ids a body carry raises above the ghosts. */
    readonly risingIds: Iterable<string>;
    /** Whether the plan holds a container animation for an incoming id. */
    readonly animated: (id: string) => boolean;
}
/**
 * The incoming ids the overlay paints above the ghosts.
 *
 * Everything the overlay paints hides whatever the live stage is doing
 * underneath, which is wrong for a shape that ARRIVES on top of a ghost:
 * it dissolves in where nobody can see it and appears in one frame when the
 * overlay is torn down (issue #146 - the wheel's centre disc is unchanged,
 * so its opaque ghost sat over the new title, body and button for the whole
 * morph). Those few move up into the overlay, above the ghosts, and the
 * copy on the stage is held invisible so the two never composite.
 *
 * Only a ghost that KEEPS its opacity counts. One that dissolves is out of
 * the way inside the first quarter, long before an arrival begins to appear,
 * so it hides nothing worth moving an animation for.
 */
export declare function resolveMorphLiftedIds(input: MorphLiftInput): Set<string>;
//# sourceMappingURL=morph-plan-lift.d.ts.map