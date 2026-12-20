import type { MorphLiftContext } from './morph-text-blend.js';
import type { MorphTextMeasure } from './morph-text-frame.js';
import type { MorphTextPiecePlan } from './morph-text-piece-plan.js';
import type { MorphPair } from './morph-types.js';
/** Which part of its source element a copy paints. */
export type MorphCopyPart = 'body' | 'text';
/** The copies that carry the text of a shape apart from its body. */
export interface MorphTextBodyPlan extends MorphTextPiecePlan {
    /** Copy id -> the part of its source it paints. */
    parts: Map<string, MorphCopyPart>;
    /** Incoming ids that rise into the overlay so the groups stay under them. */
    rising: Set<string>;
}
/** The id a body or text copy is painted under. */
export declare function morphCopyId(sourceId: string, part: MorphCopyPart): string;
/**
 * Split every matched shape whose text should be carried apart from its body.
 *
 * @param pairs - The matched pairs (object mode only).
 * @param context - The slides and what the overlay already paints, to keep
 *   whatever the incoming slide stacks above a split pair on top of it.
 * @param durationMs - The morph's duration.
 * @param measure - Text measurement; defaults to a canvas.
 */
export declare function buildMorphTextBodyPlan(pairs: readonly MorphPair[], context: MorphLiftContext, durationMs: number, measure?: MorphTextMeasure): MorphTextBodyPlan;
/**
 * Add `body`'s copies to the piece plan the overlay already paints copies
 * from, so both are hidden, stacked and painted by the same code.
 */
export declare function mergeMorphTextBodyPlan(into: MorphTextPiecePlan, body: MorphTextPiecePlan): void;
//# sourceMappingURL=morph-text-body.d.ts.map