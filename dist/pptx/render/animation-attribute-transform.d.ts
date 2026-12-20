import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { AnimationElementBox } from './animation-render-context.js';
export interface AttributeTransformState {
    opacity?: number;
    rotation?: number;
    scaleX?: number;
    scaleY?: number;
    translateX?: number;
    translateY?: number;
}
export interface AttributeTransformModel {
    progresses: number[];
    stateAt: (progress: number) => AttributeTransformState;
}
/**
 * Build a normalized playback model for supported generic `p:anim`
 * transforms. `box` is the animated shape's real rendered geometry
 * (slide-fraction units), when the caller has it; see
 * `animation-render-context.ts`. Without it, a formula that mixes axes (Grow
 * And Turn's `-#ppt_w/2` fly-in) still falls back to the effect's canned
 * timing, exactly as before.
 */
export declare function createAttributeTransformModel(anim: Pick<PptxNativeAnimation, 'attributeAnimations' | 'durationMs'>, box?: AnimationElementBox): AttributeTransformModel | undefined;
//# sourceMappingURL=animation-attribute-transform.d.ts.map