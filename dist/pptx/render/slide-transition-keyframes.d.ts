/**
 * `slide-transition-keyframes`  -  the full `@keyframes` block backing every
 * resolved slide transition. Inject it once per overlay via a `<style>` element
 * (the same pattern the element-animation engine uses for
 * `ANIMATION_KEYFRAMES_CSS`).
 *
 * Keyframe names are `pptx-tr-*`-prefixed so they never collide with the
 * element-animation keyframes (`pptx-vue-*`) or the native-animation timeline
 * keyframes (`pptx-tl-*`).
 *
 * Both {@link SLIDE_TRANSITION_KEYFRAMES} and the `*_CSS` alias point at the
 * same string  -  the bindings historically exported it under both names, so the
 * alias preserves their public surface.
 *
 * The faithful Office 2010 (`p14`) keyframes are appended (via
 * {@link P14_TRANSITION_KEYFRAMES_ALL}) so the exotic / 3-D transitions routed
 * through `getP14TransitionAnimations` animate wherever this block is injected,
 * with no per-binding wiring. {@link FRAGMENT_TRANSITION_KEYFRAMES} is appended
 * last, backing the seven multi-fragment cinematic presets resolved by
 * `getFragmentedTransitionDescriptor` (`slide-transition-fragments.ts`).
 *
 * @module render/slide-transition-keyframes
 */
/**
 * The full slide-transition `@keyframes` block: the classic set plus the
 * faithful Office 2010 (`p14`) keyframes, so both the classic and exotic / 3-D
 * transitions animate wherever this single string is injected.
 */
export declare const SLIDE_TRANSITION_KEYFRAMES: string;
/**
 * Alias of {@link SLIDE_TRANSITION_KEYFRAMES} under the `_CSS` name the Vue
 * binding historically exported.
 */
export declare const SLIDE_TRANSITION_KEYFRAMES_CSS: string;
//# sourceMappingURL=slide-transition-keyframes.d.ts.map