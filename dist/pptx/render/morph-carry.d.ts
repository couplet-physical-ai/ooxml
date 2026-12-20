/**
 * The geometry and effect CARRY animations of a morph's matched shapes: what
 * `morph-shape-carry` and `morph-effect-carry` describe, turned into the
 * animations the plan routes onto each half.
 *
 * A carry only means anything on a half whose journey is the plain box
 * journey (`translate` + `scale` from one box onto the other): it is written in
 * that box's local frame. A text box carried line for line, an in-slot rewrite
 * or an off-stage single copy travels some other way and is left alone.
 *
 * @module render/morph-carry
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphEffectPainter } from './morph-effect-carry.js';
import type { MorphCarryHalf } from './morph-shape-carry.js';
import type { MorphTextMeasure } from './morph-text-frame.js';
import type { MorphAnimationStyle, MorphMode, MorphPair } from './morph-types.js';
/** Whether both halves of a pair travel on the box journey. */
export declare function morphPairRidesBox(from: PptxElement, to: PptxElement, mode: MorphMode, measure?: MorphTextMeasure): boolean;
/** Which effects a half paints itself, rather than a ghost dissolving them over it. */
export interface MorphCarryTarget {
    /** The element id the half is painted under. */
    readonly id: string;
    readonly half: MorphCarryHalf;
    /** Whether this half is the only painter of the pair's effects. */
    readonly effects: boolean;
    /**
     * `underGhost` when the outgoing ghost dissolves over this half and paints
     * the outgoing effects itself (see `morph-effect-carry`). Defaults to `alone`.
     */
    readonly effectPainter?: MorphEffectPainter;
}
/**
 * The carry animations of one half: on its container (radii, effects, clip)
 * and on its outline path (`target: 'outline'`).
 */
export declare function buildMorphCarryAnimations(pair: MorphPair, target: MorphCarryTarget, durationMs: number, tag: string): MorphAnimationStyle[];
/** Result of {@link generateMorphCarryAnimations}. */
export interface MorphCarryResult {
    readonly animations: MorphAnimationStyle[];
    /** Pairs whose incoming half got a geometry carry (their outline needs no other tween). */
    readonly carried: ReadonlySet<MorphPair>;
}
/**
 * Carry animations for every matched pair whose halves ride the box journey.
 *
 * @param pairs - The matched pairs.
 * @param durationMs - The morph's duration.
 * @param ghostIds - Outgoing ids the overlay paints (see `resolveMorphGhostIds`).
 * @param needsCrossfade - Whether a pair's ghost dissolves over its incoming half.
 * @param inert - Whether a pair is inert (it is then not animated at all).
 * @param mode - Morph granularity.
 * @param measure - Text measurement for the text-alignment check.
 * @param incomingFadesIn - Whether a ghosted pair's incoming half fades in (see
 *   `morphPairIncomingFadesIn`). When it does not, the ghost dissolves over a
 *   full-strength half, which then fades the incoming effects in under it.
 *   Without it such a half carries no effects, as before.
 */
export declare function generateMorphCarryAnimations(pairs: readonly MorphPair[], durationMs: number, ghostIds: ReadonlySet<string>, needsCrossfade: (from: PptxElement, to: PptxElement) => boolean, inert: (from: PptxElement, to: PptxElement) => boolean, mode: MorphMode, measure?: MorphTextMeasure, incomingFadesIn?: (from: PptxElement, to: PptxElement, ghosted: boolean) => boolean): MorphCarryResult;
//# sourceMappingURL=morph-carry.d.ts.map