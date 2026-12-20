/**
 * `slide-transition-cinematic`: animation resolver + `@keyframes` for the
 * Office 2013+ (`p15` namespace) "cinematic" slide-transition family: the 3-D
 * and dramatic composites that ship with modern PowerPoint but have no
 * dedicated case in the classic {@link getSlideTransitionAnimations} switch and
 * therefore used to fall back to a flat symmetrical cross-fade.
 *
 * Handled here (all with real, distinct keyframes):
 *
 *  - 3-D rotations: `cube`, `flip`, `rotate`, `orbit` (kept in this module),
 *    and `box` (split into `slide-transition-box`: it shares Cube's OOXML
 *    element but is COM-measured as visually distinct, so it earns its own
 *    keyframe set rather than reusing Cube's)
 *  - page curl / peel: `pageCurlSingle`, `pageCurlDouble`, `peelOff`
 *  - directional / scale / rotate composites: `fallOver`, `drape`, `curtains`,
 *    `wind`, `prestige`, `fracture`, `crush`, `airplane`, `origami`
 *
 * This mirrors the {@link getP14TransitionAnimations} pattern: the resolver
 * returns `undefined` for any type it does not own, so the core resolver can
 * fall through to its own cases. The `@keyframes` string
 * ({@link CINEMATIC_TRANSITION_KEYFRAMES}) must be injected alongside the core
 * and p14 blocks (it is folded into `SLIDE_TRANSITION_KEYFRAMES`), so every
 * binding that injects that aggregate animates these with no per-binding wiring.
 *
 * All names share the `pptx-tr-*` prefix so they never collide with the
 * element-animation (`pptx-vue-*`) or timeline (`pptx-tl-*`) keyframes. Pure; no
 * framework or DOM imports.
 *
 * @module render/slide-transition-cinematic
 */
import type { PptxTransitionType } from 'ooxml-core/pptx';
import type { SlideTransitionAnimations } from './slide-transition-types.js';
/**
 * Resolve a p15 cinematic transition to its CSS `animation` descriptors, or
 * `undefined` when the type is not a cinematic transition (so the caller can
 * fall through to the classic 2-D / p14 resolvers).
 */
export declare function getCinematicTransitionAnimations(type: PptxTransitionType, durationMs: number, direction: string | undefined, orient?: string | undefined): SlideTransitionAnimations | undefined;
/**
 * `@keyframes` backing every cinematic transition. Fold into the injected
 * aggregate (`SLIDE_TRANSITION_KEYFRAMES`) so these animate wherever it is
 * injected. `pptx-tr-fade-in` (reused by wind/fracture/airplane incoming) is
 * already defined in the core block, so it is intentionally not redefined here.
 */
export declare const CINEMATIC_TRANSITION_KEYFRAMES: string;
//# sourceMappingURL=slide-transition-cinematic.d.ts.map