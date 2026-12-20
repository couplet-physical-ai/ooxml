/**
 * A morphing shape's EFFECTS (outer shadow, glow) carried the way PowerPoint
 * carries them.
 *
 * Measured on PowerPoint 16 (`CreateVideo`, 60 fps, 720p, Morph by object,
 * 2 s) on a rectangle with a hard black outer shadow (20 pt at 45 degrees, no
 * blur) growing from 200 x 120 pt to 440 x 240 pt: mid-morph there are TWO
 * shadows, one offset `20 pt * W(p) / W0` (the outgoing shadow riding the box)
 * and one `20 pt * W(p) / W1` (the incoming one). Where the box has grown
 * 0.12, 0.23, 0.36, 0.48, 0.59, 0.68, 0.76, 0.83, 0.89, 0.93 of the way, the
 * outer one's alpha reads 0.90, 0.80, 0.67, 0.54, 0.44, 0.35, 0.27, 0.20, 0.14,
 * 0.08 and the inner one's 0.16, 0.27, 0.40, 0.53, 0.61, 0.71, 0.80, 0.85,
 * 0.92, 0.95: `1 - p` and `p` of the morph's eased progress within 0.05, and
 * where the two overlap the shadow stays fully opaque (at 50 % transparency
 * it holds 0.52; with a fill change too, the same). A glow and a soft edge
 * dissolve the same way, two renders each riding the box: a 20 pt soft edge's
 * profile across the right edge is fitted within 0.002-0.005 coverage at every
 * frame by `(1 - p) F(x / k0) + p F(x / k1)`, against 0.02-0.07 for one
 * feather of either end riding the box. A shadow whose
 * distance and blur change in place (10 -> 50 pt, 0 -> 30 pt) fades its new
 * extent in on `p`. PowerPoint cross-dissolves the two ends' effects; the body
 * is ONE shape mid-morph (see `morph-shape-carry`).
 *
 * A CSS `box-shadow` list paints both shadows on the half's own container, in
 * its local frame, plus the layers `morph-effect-shadow` adds where they
 * overlap so the stack sums like a dissolve instead of dipping. A glow is a
 * `drop-shadow()` chain fitted by `morph-effect-glow`. Both are baked as
 * keyframes on the morph's eased progress, since the overlap's alpha is not
 * linear in it.
 *
 * Under a ghost: when the outgoing ghost dissolves over a half that stays at
 * full strength (an opaque body whose fill changed), the ghost paints the
 * outgoing effects itself, fading on `1 - p`, so the incoming half only fades
 * its own in, with the overlap solved for the ghost on top. A half that fades
 * in as well is left alone: it dissolves with its ghost in one additive group
 * when the overlay lifts it (`morph-crossfade-group`), which is the measured
 * blend already.
 *
 * Not carried here: a soft edge. It is an SVG filter fixed in the element's own
 * frame, which no keyframe can reach, so a soft-edged pair dissolves its two
 * renders additively in a crossfade group instead (`morph-soft-edge-blend`).
 * Several drop-shadows on one end (a glow and a line glow)
 * have no chain to fit and run each one's radius and colour across instead.
 *
 * @module render/morph-effect-carry
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphCarryHalf } from './morph-shape-carry.js';
/**
 * Whether two shapes paint different container effects (shadow, glow), so a
 * pair that does not move still has something to morph: PowerPoint fades a
 * shadow whose distance or blur changed in place (see the module notes).
 */
export declare function morphEffectsDiffer(from: PptxElement, to: PptxElement): boolean;
/** What an effect carry adds to one half's container. */
export interface MorphEffectCarry {
    /** A keyframes body (stops on the morph's eased progress), run with `linear` timing. */
    readonly keyframes: string;
    /** CSS to emit before the keyframes (the `@property` the keyframes animate). */
    readonly prelude?: string;
}
/**
 * Who paints the outgoing effects: the half itself (`alone`), or the ghost
 * dissolving over a half that stays at full strength (`underGhost`).
 */
export type MorphEffectPainter = 'alone' | 'underGhost';
/**
 * The effect carry for one half of a pair, or `undefined` when both ends'
 * effects land identically in that half's frame.
 *
 * @param painter - `alone` when this half is the only painter of the pair's
 *   effects; `underGhost` when the outgoing ghost dissolves over this
 *   (incoming, full-strength) half and paints the outgoing effects itself.
 */
export declare function buildMorphEffectCarry(from: PptxElement, to: PptxElement, half: MorphCarryHalf, painter?: MorphEffectPainter): MorphEffectCarry | undefined;
//# sourceMappingURL=morph-effect-carry.d.ts.map