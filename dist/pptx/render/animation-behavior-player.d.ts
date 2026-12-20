/**
 * `animation-behavior-player` - plays a composed PowerPoint entrance/exit
 * effect from its own behaviour tree (`PptxNativeAnimation.behaviors`)
 * instead of a canned keyframe keyed on the preset id.
 *
 * Every behaviour runs on its own clock (`animation-behavior-timing`); at any
 * instant the ones that have started are applied in start order (later start
 * wins, document order breaks ties, as in SMIL), each holding its end value
 * once finished. `p:anim` geometry (`ppt_x`/`ppt_y`/`ppt_w`/`ppt_h`) resolves
 * against the shape's authored box, `p:animScale` multiplies the size,
 * `p:animRot` and `style.rotation` turn it, `p:animMotion` offsets it, a
 * `fade` `p:animEffect` drives opacity, a `wipe` one an element-local mask
 * (Peek, Ease In, Bounce), and `style.visibility` shows/hides it. Other
 * filters are ignored; the transform still plays.
 *
 * @module render/animation-behavior-player
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { RevealEdge } from './animation-mask-reveal.js';
import type { AnimationElementBox } from './animation-render-context.js';
/** The element's visual state at one instant, relative to its resting box. */
export interface BehaviorFrame {
    /** Centre offset from rest, in slide fractions. */
    dx: number;
    dy: number;
    scaleX: number;
    scaleY: number;
    /** Degrees clockwise. */
    rotation: number;
    /** `xshear` as a shear factor (x offset per unit of height). */
    shearX: number;
    opacity: number;
    /** Element-local wipe reveal (see `maskEdgePartialDecl`), when the tree has one. */
    wipe?: {
        edge: RevealEdge;
        revealed: number;
    };
}
export interface BehaviorPlayer {
    /** Effect duration the clocks were resolved against, in ms. */
    durationMs: number;
    /** Effect-relative times (ms) where a behaviour starts, ends, reverses or hits a stop. */
    breakpointsMs: number[];
    /** True when every behaviour is linear between breakpoints. */
    piecewiseLinear: boolean;
    frameAt(timeMs: number): BehaviorFrame;
}
/**
 * Build a player for an entrance/exit whose behaviour tree carries a
 * transform, or `undefined` when there is no tree, no box to resolve the
 * formulas against, or a behaviour this player cannot represent (the caller
 * then keeps its existing preset path).
 */
export declare function createBehaviorPlayer(anim: Pick<PptxNativeAnimation, 'behaviors' | 'durationMs' | 'presetClass' | 'accel' | 'decel'>, box: AnimationElementBox | undefined): BehaviorPlayer | undefined;
//# sourceMappingURL=animation-behavior-player.d.ts.map