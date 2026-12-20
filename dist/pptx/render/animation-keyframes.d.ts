/**
 * `animation-keyframes` - CSS `@keyframes` definitions for every static
 * native-animation effect, keyed by {@link EffectName}. Pure data + a lookup
 * helper. Names are prefixed `pptx-` (distinct from `animation-css`'s
 * `pptx-vue-` editor-preset keyframes).
 *
 * The entrance/exit/emphasis base tables each live in their own module (kept
 * under the repo's file-size guideline); this module composes them into the
 * single {@link getEffectKeyframes} lookup.
 *
 * @module render/animation-keyframes
 */
import type { EffectName } from './animation-timeline-types.js';
export declare function getEffectKeyframes(effect: EffectName): string;
//# sourceMappingURL=animation-keyframes.d.ts.map