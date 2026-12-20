/**
 * The `filter` that cross-dissolves a morphing shape's two glows the way
 * PowerPoint does.
 *
 * Measured on PowerPoint 16 (`CreateVideo`, 60 fps, 720p, Morph by object,
 * 2 s) on a rectangle with a 20 pt yellow glow growing from 200 x 120 pt to
 * 440 x 240 pt: the halo beyond the body's right edge is fitted within 0.008
 * (0-1 of full glow) at every frame by `(1 - p) G(x / k0) + p G(x / k1)`, the
 * outgoing and the incoming glow each riding the box (`k = W(p) / W`) and
 * dissolving on the morph's eased progress, and only within 0.017 by the best
 * single glow of any width. So PowerPoint dissolves two glows, as it does two
 * shadows, rather than widening one.
 *
 * A glow is a `drop-shadow()`, and a filter list cannot sum two of them: the
 * second one shadows the first one's output, glow and all. Painting the
 * NARROWER glow first and the wider one over the result keeps that error
 * small, and the two alphas are fitted per keyframe (Gauss-Newton on a 1-D
 * profile across a straight edge, `drop-shadow` being a Gaussian of the
 * silhouette) so the chain lands on the dissolve; in that model the fit is
 * within 0.002 alpha of the dissolve where the plain fades are 0.005-0.02 off
 * and one widening glow 0.007-0.01 off.
 *
 * @module render/morph-effect-glow
 */
/** One end's glow: its blur radius in the half's local px and its colour alpha. */
export interface GlowEnd {
    readonly radius: number;
    readonly alpha: number;
}
/**
 * The two alphas of the chain (narrow glow first, wide glow second) that best
 * paint `(1 - p) A + p B` at progress `p`, where `a` is the outgoing glow and
 * `b` the incoming one, both in the same frame.
 */
export declare function fitGlowChain(a: GlowEnd, b: GlowEnd, p: number): [number, number];
/**
 * The incoming glow's alpha under a ghost that paints the outgoing glow at
 * `1 - p` OVER it, so the two composite to `(1 - p) A + p B`. Least squares
 * on the same profile.
 */
export declare function fitGlowUnderGhost(a: GlowEnd, b: GlowEnd, p: number): number;
//# sourceMappingURL=morph-effect-glow.d.ts.map