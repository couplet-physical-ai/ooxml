/**
 * `animation-keyframes-scale-spin`: CSS `@keyframes` definitions for the
 * `stretch` and `newsflash` SMIL/ECMA-376 `p:animEffect/@filter` families
 * (see `animation-filter-effects`'s module doc for how these fit the rest of
 * the filter fallback). Split out of `animation-keyframes` to keep that
 * file under the repo's file-size guideline; merged back into its
 * `KEYFRAME_DEFINITIONS` lookup table.
 *
 * Neither family has a dedicated mask shape (`animation-mask-reveal`):
 * both are transform-only, not reveals.
 *  - `stretch` is a directional non-uniform SCALE: the element stretches out
 *    from the named edge (pinned there via `transform-origin`) past its
 *    resting size, then snaps back, standing in for the classic "elastic
 *    bar" stretch transition.
 *  - `newsflash` is a spin-and-zoom from/to a near-zero point: rotation
 *    settles to/from 0deg as scale grows/shrinks from/to near zero, with a
 *    small overshoot for a "snap into place" read, approximating
 *    PowerPoint's own Newsflash effect.
 *
 * @module render/animation-keyframes-scale-spin
 */
type ScaleSpinEffectName = 'stretchInLeft' | 'stretchInRight' | 'stretchInTop' | 'stretchInBottom' | 'stretchOutLeft' | 'stretchOutRight' | 'stretchOutTop' | 'stretchOutBottom' | 'newsflashIn' | 'newsflashOut';
export declare const SCALE_SPIN_KEYFRAME_DEFINITIONS: Record<ScaleSpinEffectName, string>;
export {};
//# sourceMappingURL=animation-keyframes-scale-spin.d.ts.map