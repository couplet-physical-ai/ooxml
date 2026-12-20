/**
 * `animation-css`  -  pure mapping from a core animation preset to CSS.
 *
 * Given a high-level {@link PptxElementAnimation} (an entrance / emphasis /
 * exit preset id plus `durationMs` / `delayMs`), this module produces the CSS
 * needed to play that effect:
 *
 *  - {@link resolveAnimationCss} returns the `animation-name` plus an inline
 *    `style` map (`animation-name` / `-duration` / `-delay` / `-fill-mode` /
 *    `-timing-function`) to apply to the rendered element.
 *  - {@link ANIMATION_KEYFRAMES_CSS} is the full set of `@keyframes`
 *    definitions referenced by those animation names, ready to inject once via
 *    a single `<style>` element.
 *
 * The {@link PptxElementAnimation} entrance / exit / emphasis fields carry a
 * {@link PptxAnimationPreset} string (e.g. `"fadeIn"`, `"flyIn"`, `"spin"`),
 * not the editor catalog `entr.N` ids  -  so this module maps those string
 * presets. Unknown / unmapped presets fall back to a sensible default (fade).
 *
 * This module is intentionally framework-light: it has no Vue imports and is a
 * pure function of its inputs, which keeps it trivially unit-testable and
 * reusable by the playback composable.
 *
 * @module composables/animation-css
 */
import type { PptxElementAnimation } from 'ooxml-core/pptx';
/**
 * The kind of effect a {@link PptxElementAnimation} is playing. Determines the
 * default CSS `animation-fill-mode` and the initial (pre-play) visibility.
 */
export type AnimationKind = 'entrance' | 'emphasis' | 'exit';
/**
 * Result of mapping a {@link PptxElementAnimation} to CSS.
 */
export interface AnimationCssResult {
    /** The `@keyframes` name to reference (always present in {@link ANIMATION_KEYFRAMES_CSS}). */
    animationName: string;
    /**
     * Inline CSS properties to apply to the element. Keys are kebab-case CSS
     * property names (`animation-name`, `animation-duration`, …) so the map can
     * be spread directly onto an element `style` object or serialised as-is.
     */
    style: Record<string, string>;
    /** Which effect bucket this animation belongs to. */
    kind: AnimationKind;
}
/**
 * Maps a single {@link PptxElementAnimation} to the CSS required to play it.
 *
 * The returned {@link AnimationCssResult.style} map is suitable to spread onto
 * an element's inline style. The referenced `animation-name` is always one of
 * the keyframes contained in {@link ANIMATION_KEYFRAMES_CSS}.
 *
 * @example
 * ```ts
 * resolveAnimationCss({ elementId: "t1", entrance: "fadeIn", durationMs: 600 });
 * // => { animationName: "pptx-vue-fadeIn", kind: "entrance",
 * //      style: { "animation-name": "pptx-vue-fadeIn", "animation-duration": "600ms", ... } }
 * ```
 */
export declare function resolveAnimationCss(animation: PptxElementAnimation): AnimationCssResult | undefined;
/**
 * Returns the inline style an element should carry *before* its entrance
 * animation plays  -  i.e. hidden. Emphasis / exit effects start from the
 * element's normal visible state, so they return an empty map.
 *
 * Useful for pre-seeding elements that have a pending entrance so they don't
 * flash visible for a frame before playback begins.
 */
export declare function initialHiddenStyle(animation: PptxElementAnimation): Record<string, string>;
/**
 * All `@keyframes` blocks referenced by {@link resolveAnimationCss}. Inject this
 * once into a single `<style>` element in the presentation host. Every name is
 * prefixed with `pptx-vue-` to avoid collisions with host-page styles.
 */
export declare const ANIMATION_KEYFRAMES_CSS: string;
//# sourceMappingURL=animation-css.d.ts.map