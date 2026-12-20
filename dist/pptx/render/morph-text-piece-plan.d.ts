import type { MorphCrossfadeGroup } from './morph-crossfade-group.js';
import type { MorphTextMeasure } from './morph-text-frame.js';
import type { MorphPair } from './morph-types.js';
/** What the plan adds for the pairs carried piece by piece. */
export interface MorphTextPiecePlan {
    /** The pairs replaced by pieces. */
    pairs: MorphPair[];
    /** One group per piece, in the pairs' order. */
    groups: MorphCrossfadeGroup[];
    /** Copy id -> CSS `animation` shorthand, for the outgoing and incoming copies. */
    outgoingAnimations: Map<string, string>;
    incomingAnimations: Map<string, string>;
    keyframes: string[];
    /**
     * Copy id -> the id of the element it copies. A copy may be taller than its
     * source (see `MorphTextPieceSplit`); a binding that clones the source's node
     * gives the clone the copy's height.
     */
    sources: Map<string, string>;
}
/** The id a piece copy is painted under. */
export declare function morphTextPieceId(sourceId: string, index: number): string;
/**
 * Split every matched text pair whose layout changed into its pieces.
 *
 * Only pairs whose ghost is painted qualify, and only those the whole-box
 * text mapping (`resolveMorphTextAlignment`) cannot carry: a pair it carries
 * already moves exactly, and one it refuses for a reason other than its line
 * breaks is refused here too.
 *
 * @param pairs - The matched pairs.
 * @param ghostIds - Outgoing ids the overlay paints.
 * @param durationMs - The morph's duration.
 * @param measure - Text measurement; defaults to a canvas.
 */
export declare function buildMorphTextPiecePlan(pairs: readonly MorphPair[], ghostIds: ReadonlySet<string>, durationMs: number, measure?: MorphTextMeasure): MorphTextPiecePlan;
//# sourceMappingURL=morph-text-piece-plan.d.ts.map