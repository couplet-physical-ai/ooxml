/**
 * Which matched pairs have their text carried apart from the whole element,
 * and the copies that carry it: piece by piece, glyph by glyph, or body apart
 * from text (see `morph-text-piece-plan`, `morph-text-glyph-plan`,
 * `morph-text-body`). One dispatch for the three, in the order they claim
 * pairs, so no pair is carried twice.
 *
 * @module render/morph-plan-carry
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphTextBodyPlan } from './morph-text-body.js';
import type { MorphTextMeasure } from './morph-text-frame.js';
import type { MorphTextPiecePlan } from './morph-text-piece-plan.js';
import type { MorphMode, MorphPair } from './morph-types.js';
/** Everything {@link planMorphTextCarry} reads about the transition. */
export interface MorphTextCarryInput {
    readonly mode: MorphMode;
    readonly durationMs: number;
    readonly measureText: MorphTextMeasure | undefined;
    readonly pairs: readonly MorphPair[];
    readonly ghostIds: ReadonlySet<string>;
    readonly flattenedOutgoing: readonly PptxElement[];
    readonly flattenedIncoming: readonly PptxElement[];
    /** Whether the plan holds a container animation for an incoming id yet. */
    readonly animated: (id: string) => boolean;
    readonly outlineAnimations: Map<string, string>;
    readonly customGeometryAnimations: Map<string, string>;
    readonly outlineStrandAnimations: Map<string, string[]>;
}
/** The copies that carry text apart from its element. */
export interface MorphTextCarry {
    /** Outgoing text id -> the incoming text it adopts the layout of while offstage. */
    offstageRestyles: Map<string, PptxElement>;
    /** Piece, glyph and body copies merged into one plan. */
    pieces: MorphTextPiecePlan;
    /** The body-apart-from-text half of {@link MorphTextCarry.pieces}. */
    bodies: MorphTextBodyPlan;
}
/** Plan every text carry of the transition and merge them into one piece plan. */
export declare function planMorphTextCarry(input: MorphTextCarryInput): MorphTextCarry;
//# sourceMappingURL=morph-plan-carry.d.ts.map