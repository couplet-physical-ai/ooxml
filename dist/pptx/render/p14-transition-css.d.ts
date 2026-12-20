/**
 * `p14-transition-css`  -  animation resolver for the Office 2010 (`p14`
 * namespace) slide transitions. Maps each p14 transition type to the faithful
 * per-effect CSS `animation` descriptors whose `@keyframes` live in
 * `p14-transition-keyframes`.
 *
 * This is the high-fidelity counterpart to the 2-D approximations the core
 * `getSlideTransitionAnimations` emits for the same exotic types. Returns
 * `undefined` for any type that is not a p14 transition, so callers can fall
 * back to the core resolver.
 *
 * Pure; no framework or DOM imports.
 *
 * @module render/p14-transition-css
 */
import type { PptxTransitionType } from 'ooxml-core/pptx';
import type { SlideTransitionAnimations } from './slide-transition-types.js';
/**
 * Return CSS animation descriptors for p14 transition types. Returns
 * `undefined` when the type is not a p14 transition.
 */
export declare function getP14TransitionAnimations(type: PptxTransitionType, durationMs: number, direction: string | undefined, orient?: string | undefined, pattern?: string | undefined): SlideTransitionAnimations | undefined;
//# sourceMappingURL=p14-transition-css.d.ts.map