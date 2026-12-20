/**
 * `animation-directional`: generate direction-aware `@keyframes` for the
 * mask-reveal family of entrance/exit effects (wipe, peek, blinds, split) so a
 * `p:cTn/@presetSubtype` direction code is honoured, not just for Fly.
 *
 * Two different subtype encodings are in play (verified against
 * PowerPoint-authored XML, which pairs each subtype with an explicit
 * `p:animEffect/@filter` direction):
 *  - Fly / Peek / Blinds use the origin-edge bitmask (1=top, 2=right,
 *    4=bottom, 8=left): the code names the edge the object/reveal comes FROM.
 *  - Wipe uses the same bitmask for the edge the wipe works from: subtype 1
 *    = `wipe(up)` reveals from the top edge; the exit conceals from the top,
 *    so what is left of the shape retreats toward the bottom edge.
 *  - Split uses barn-door variant codes (21 = `barn(inVertical)`, etc.).
 *
 * The reveals are CSS `mask` sweeps rather than `clip-path` keyframes: a
 * `clip-path` animation REPLACES the element's own geometry clip (parallelogram
 * outlines, image crops), flooding the bounding box with fill mid-animation.
 * See `animation-mask-reveal`.
 *
 * @module render/animation-directional
 */
import type { EffectName } from './animation-timeline-types.js';
/**
 * Build a directional `@keyframes` block for a mask-reveal entrance/exit
 * effect, or `undefined` when the effect is not directional or no direction
 * subtype was supplied (so the caller keeps the static preset).
 */
export declare function buildDirectionalKeyframe(effect: EffectName, subtype: number | undefined, uid: number): {
    keyframeName: string;
    css: string;
} | undefined;
//# sourceMappingURL=animation-directional.d.ts.map