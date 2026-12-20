/**
 * `animation-timeline-helpers` - pure helpers for the native-animation timeline:
 * effect resolution, dynamic (motion-path / rotation / scale / colour) keyframe
 * generation, default durations, fill-mode mapping, and click-group finalisation.
 *
 * Two dynamic-keyframe builders coexist (with deliberately distinct keyframe
 * name prefixes so the two playback models never collide):
 *  - {@link buildDynamicKeyframes} (plural) - `pptx-motionPath-*` / `pptx-rotateBy-*`
 *    / `pptx-scaleBy-*`. Used by the flat {@link AnimationStep} sequencer.
 *  - {@link buildDynamicKeyframe} (singular) - `pptx-tl-motion-*` / `pptx-tl-rotate-*`
 *    / `pptx-tl-scale-*`, plus motion-path auto-rotate. Used by the click-group
 *    {@link buildTimeline} engine.
 *
 * @module render/animation-timeline-helpers
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { AnimationElementBox, AnimationRenderContext } from './animation-render-context.js';
import type { EffectName } from './animation-timeline-types.js';
/**
 * Resolve the static {@link EffectName} for a native animation from its
 * `presetClass` + `presetId`. Returns `undefined` for path/motion/rotation/scale
 * animations (which are handled dynamically) and for unknown ids.
 *
 * `presetId` is the PRIMARY selector. When it is absent, or present but not
 * in {@link PRESET_ID_TO_EFFECT} (a preset a tool other than PowerPoint wrote,
 * or one this catalogue does not yet cover), the animation's parsed
 * `p:animEffect/@filter` (`anim.effectFilter`) is consulted as a FALLBACK via
 * `resolveFilterEffect`, so a deck whose only description of the effect is
 * the filter string (no recognisable `presetId`) still resolves to a real
 * effect instead of falling straight to the neutral safety net. `path`-class
 * animations (motion path) never consult the filter: `p:animEffect` filters
 * describe reveal/conceal transitions, not motion.
 *
 * @param pixelateMosaic - Forwarded to {@link resolveFilterEffect} unchanged;
 *   see its doc for the `pixelate` filter family default (snap to end state,
 *   matching PowerPoint) versus this opt-in mosaic override.
 */
export declare function resolveEffect(anim: PptxNativeAnimation, pixelateMosaic?: boolean): EffectName | undefined;
/**
 * The animated element's real box + the deck's theme colour map, when the
 * caller built one (see `animation-render-context.ts`). Resolves cross-axis
 * `p:anim` geometry formulas (Grow And Turn's `-#ppt_w/2` fly-in) and
 * scheme-colour (`a:schemeClr`) ramp stops that would otherwise fall back to
 * canned timing / be dropped.
 */
export declare function boxForAnimation(anim: PptxNativeAnimation, renderContext: AnimationRenderContext | undefined): AnimationElementBox | undefined;
/**
 * Build a dynamic CSS `@keyframes` block for motion path, rotation, scale, or
 * colour animations that don't map to a static effect preset. Uses the
 * `pptx-motionPath-*` / `pptx-rotateBy-*` / `pptx-scaleBy-*` / `pptx-color-*`
 * name prefixes (flat-sequence model).
 */
export declare function buildDynamicKeyframes(anim: PptxNativeAnimation, uid: number, renderContext?: AnimationRenderContext): {
    keyframeName: string;
    css: string;
} | undefined;
/**
 * Build a dynamic CSS `@keyframes` block for the click-group timeline engine.
 * Uses the `pptx-tl-motion-*` / `pptx-tl-rotate-*` / `pptx-tl-scale-*` /
 * `pptx-tl-color-*` prefixes and supports motion-path auto-rotate.
 */
export declare function buildDynamicKeyframe(anim: PptxNativeAnimation, uid: number, renderContext?: AnimationRenderContext): {
    keyframeName: string;
    css: string;
} | undefined;
export { cssKeyframeName, defaultDuration, fillModeForClass, finalizeClickGroup, } from './animation-timeline-group-helpers.js';
//# sourceMappingURL=animation-timeline-helpers.d.ts.map