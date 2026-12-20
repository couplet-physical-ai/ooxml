/**
 * Snapshot the static shape colours that a relative `p:animClr/p:by/p:hsl`
 * keyframe uses after the binding relinquishes its ordinary fill / stroke.
 * Kept framework-neutral so all five renderers feed the same CSS variables.
 */
import type { PptxElement, ShapeStyle } from 'ooxml-core/pptx';
import type { CssStyleMap } from './element-style-transform.js';
export interface AnimationColorBaseStyleOptions {
    animatesFill?: boolean;
    animatesStroke?: boolean;
    parentGroupFill?: ShapeStyle;
}
/**
 * Build CSS custom properties only while a paint animation is active, keeping
 * ordinary rendering and existing style snapshots unchanged.
 */
export declare function getAnimationColorBaseStyle(element: PptxElement, options?: AnimationColorBaseStyleOptions): CssStyleMap;
//# sourceMappingURL=animation-color-base-style.d.ts.map