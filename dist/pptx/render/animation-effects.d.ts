/**
 * `animation-effects`  -  pure initial-style resolution for native-animation
 * entrance effects. Returns a neutral {@link AnimationStyle} (camelCase inline
 * style map); bindings cast it to their framework style type at the boundary.
 *
 * @module render/animation-effects
 */
import type { PptxAnimationPreset, PptxNativeAnimation } from 'ooxml-core/pptx';
import type { AnimationStyle, EffectName } from './animation-timeline-types.js';
/**
 * Returns the initial CSS styles for an element before its entrance animation
 * plays. For mask-reveal animations the element is visible but fully masked
 * out (a mask composites with the element's own geometry `clip-path`, which a
 * `clip-path` keyframe would clobber); for all other entrances it starts fully
 * transparent.
 */
export declare function getInitialStyleForEffect(effect: EffectName): AnimationStyle;
export declare function getAnimationInitialStyle(preset: PptxAnimationPreset | undefined, nativeAnimation?: PptxNativeAnimation): AnimationStyle;
//# sourceMappingURL=animation-effects.d.ts.map