import type { MorphAnimationStyle, MorphTextToken } from './morph-types.js';
/** Classification of a token across the two text states. */
export type MorphTokenChange = 'shared' | 'added' | 'removed';
/** A single diff entry aligning a from-token and/or a to-token. */
export interface MorphTokenOp {
    change: MorphTokenChange;
    from: MorphTextToken | null;
    to: MorphTextToken | null;
    /** Original index in the from-token list, or -1 for added tokens. */
    fromIndex: number;
    /** Original index in the to-token list, or -1 for removed tokens. */
    toIndex: number;
}
/**
 * Diff two ordered token lists into shared/added/removed operations using an
 * LCS backtrace. Shared tokens preserve order and repetition; insertions and
 * deletions are emitted in their natural sequence position.
 *
 * @param fromTokens Tokens from the outgoing element.
 * @param toTokens   Tokens from the incoming element.
 * @returns Ordered diff operations describing the token-level transition.
 */
export declare function diffTokens(fromTokens: MorphTextToken[], toTokens: MorphTextToken[]): MorphTokenOp[];
/**
 * Build per-token CSS animations from a token diff. Shared tokens animate their
 * position/size/colour between states; added tokens fade in; removed tokens
 * fade out. Element ids embed the originating token index so bindings can map
 * a generated `<span>` to its keyframe.
 *
 * @param ops        Ordered token diff from {@link diffTokens}.
 * @param fromId     The outgoing element id (used for removed tokens).
 * @param toId       The incoming element id (used for shared/added tokens).
 * @param durationMs Animation duration in milliseconds.
 * @param pairIndex  Index of the owning element pair for unique naming.
 * @returns Per-token animation style descriptors.
 */
export declare function buildTokenMorphAnimations(ops: MorphTokenOp[], fromId: string, toId: string, durationMs: number, pairIndex: number): MorphAnimationStyle[];
//# sourceMappingURL=morph-text-tokens.d.ts.map