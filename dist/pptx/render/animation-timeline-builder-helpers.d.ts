/**
 * `animation-timeline-builder-helpers` - small pure helpers used by
 * `animation-timeline-builder`'s click-group and sequence builders, split out
 * to keep those modules under the file-size limit.
 *
 * @module render/animation-timeline-builder-helpers
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { EffectName, TimelineStep } from './animation-timeline-types.js';
/** Clamp a value into the closed unit interval. */
export declare function clamp01(value: number): number;
/**
 * Map an animation's parsed `accel`/`decel` fractions to a CSS timing function
 * (see `cssEasingForAccelDecel`): neither set plays at constant speed
 * (`linear`), like PowerPoint; otherwise PowerPoint's exact speed-up / cruise
 * / slow-down profile.
 */
export declare function cssEasingForAnimation(anim: PptxNativeAnimation): string;
/**
 * Resolve the active-color-animation paint targets for a step, or `undefined`
 * when the animation drives no fill / stroke colour (so the field stays absent).
 *
 * `tavColorApplied` must be `true` only when `buildColorTavKeyframe`
 * actually produced a keyframe block for this step: `anim.attrName` alone
 * isn't enough, because it can name a colour attribute whose `p:tavLst`
 * stops couldn't be resolved to CSS colours (e.g. scheme-colour tokens), in
 * which case the step falls back to an unrelated effect and must NOT be
 * flagged as animating fill/stroke, or the renderer would suppress the
 * shape's static paint for an animation that never actually runs.
 */
export declare function stepColorTargets(anim: PptxNativeAnimation, tavColorApplied: boolean): TimelineStep['colorTargets'];
/**
 * Resolve a fallback {@link EffectName} for an animation whose preset we do
 * not model (no static effect and no dynamic keyframe).
 *
 * Without this, an unmapped animation was silently dropped, which broke slide
 * visibility semantics: an unmapped **entrance** was never registered as
 * hidden-until-its-start, so it stayed visible from the very first frame; an
 * unmapped **exit** never hid its element. We substitute a neutral fade so the
 * element still transitions in (entrance) or out (exit) at the correct time.
 *
 * Emphasis / motion-path presets carry no show/hide semantics, so a missing
 * one is safe to skip and returns `undefined`.
 */
export declare function fallbackEffectForClass(presetClass: PptxNativeAnimation['presetClass']): EffectName | undefined;
/**
 * An emphasis whose visible work is entirely a `p:set`/`p:anim` text-style
 * change (no mapped preset effect, no transform). Such a step must not fall
 * through to the neutral `pulse` safety net.
 */
export declare function isTextStyleOnlyEmphasis(anim: PptxNativeAnimation): boolean;
//# sourceMappingURL=animation-timeline-builder-helpers.d.ts.map