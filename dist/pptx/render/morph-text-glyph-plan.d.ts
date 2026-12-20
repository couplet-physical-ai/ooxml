import type { MorphTextAlignment, MorphTextMeasure } from './morph-text-frame.js';
import type { MorphGlyphCell } from './morph-text-glyphs.js';
import type { MorphTextInkMeasure } from './morph-text-ink.js';
import type { MorphTextPiecePlan } from './morph-text-piece-plan.js';
import type { MorphPair } from './morph-types.js';
type Turn = NonNullable<MorphTextAlignment['turn']>;
type Centres = NonNullable<MorphTextAlignment['centres']>;
/** A turning pair, resolved for glyph copies. */
export interface MorphGlyphTurn {
    alignment: MorphTextAlignment & {
        turn: Turn;
        centres: Centres;
    };
    cellsFrom: MorphGlyphCell[];
    cellsTo: MorphGlyphCell[];
}
/** Resolve `pair` for glyph copies, or `undefined` when its whole-box turn stands. */
export declare function resolveMorphGlyphTurn(pair: MorphPair, ghostIds: ReadonlySet<string>, measure?: MorphTextMeasure, ink?: MorphTextInkMeasure | undefined): MorphGlyphTurn | undefined;
/** The id a glyph copy is painted under. */
export declare function morphGlyphId(sourceId: string, index: number): string;
/**
 * The glyph copies of every turning pair whose type changes with its angle.
 *
 * @param pairs - The matched pairs (object mode only).
 * @param ghostIds - Outgoing ids the overlay paints.
 * @param durationMs - The morph's duration.
 * @param measure - Text measurement; defaults to a canvas.
 */
export declare function buildMorphTextGlyphPlan(pairs: readonly MorphPair[], ghostIds: ReadonlySet<string>, durationMs: number, measure?: MorphTextMeasure): MorphTextPiecePlan;
export {};
//# sourceMappingURL=morph-text-glyph-plan.d.ts.map