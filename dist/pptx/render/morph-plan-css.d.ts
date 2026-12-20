import type { MorphTransitionPlan } from './morph-plan-types.js';
/**
 * Render a plan as a self-contained stylesheet that drives the morph purely
 * through CSS, with no per-element prop plumbing.
 *
 * Every binding already stamps `data-element-id` on each rendered element, so
 * scoping rules to an ancestor carrying `scopeAttribute` is enough to animate
 * a whole slide. This is what lets Vue / Angular / Svelte / Vanilla play a
 * morph without threading an animation map through their slide-stage
 * components.
 *
 * @param plan - The plan to render.
 * @param scopeAttribute - Attribute (already present on the ancestor) that
 *   scopes these rules, e.g. `data-pptx-morph-incoming`. Pass an empty string
 *   to emit document-level rules: element ids embed their slide path, so they
 *   are unique to the slide being animated and need no ancestor to disambiguate.
 *   That is what lets a binding whose incoming slide is rendered OUTSIDE the
 *   overlay (Angular, React) still drive it from here.
 * @param which - Which half to emit: the live stage's `incoming` elements, the
 *   overlay's `outgoing` ghosts, or the `lifted` copies the overlay paints over
 *   those ghosts (see {@link MorphTransitionPlan.overlayIncomingElements}).
 * @returns Keyframes plus the scoped `animation` rules, ready to inject.
 */
export declare function buildMorphScopedCss(plan: MorphTransitionPlan, scopeAttribute: string, which?: 'incoming' | 'outgoing' | 'lifted'): string;
/**
 * Just the `animation` rules of a plan, with no `@keyframes` block.
 *
 * For a binding that already injects {@link MorphTransitionPlan.keyframesCss}
 * itself and applies the element-level animations some other way (React merges
 * them into its per-element animation state), but still needs the descendant
 * rules that {@link MorphTransitionPlan.incomingImageAnimations} cannot be
 * expressed as an inline style for.
 *
 * @param plan - The plan to render.
 * @param scopeAttribute - As {@link buildMorphScopedCss}.
 * @param which - Which half of the transition to emit.
 * @param only - `'image'` emits only the `<img>` descendant rules; omit for all.
 * @returns The newline-joined rules (no trailing newline); `''` when there are none.
 */
export declare function buildMorphAnimationRules(plan: MorphTransitionPlan, scopeAttribute: string, which?: 'incoming' | 'outgoing' | 'lifted', only?: 'image'): string;
/**
 * The outline-path rules of a plan (see
 * {@link MorphTransitionPlan.outlineAnimations}), keyed on `keyAttribute`.
 *
 * {@link buildMorphAnimationRules} keys them on `data-element-id`; a binding
 * whose overlay paints its halves without that attribute (React's overlay
 * wraps each one in a `data-pptx-morph-outgoing` / `data-pptx-morph-lifted`
 * element named after its id instead) passes that attribute. A re-pathed
 * outline animates the CSS `d` property, so the rules sit behind a support
 * check; without it the static path stays, scaled with its box as before.
 *
 * @returns The rules, or `''` when the plan re-paths no outline.
 */
export declare function buildMorphOutlineRules(plan: MorphTransitionPlan, keyAttribute: string, prefix?: string): string;
//# sourceMappingURL=morph-plan-css.d.ts.map