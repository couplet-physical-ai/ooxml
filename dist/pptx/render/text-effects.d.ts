/**
 * Text effect CSS builders (shadow / inner-shadow / glow / blur / HSL /
 * alpha), shared by every binding's text renderer.
 *
 * Pure, framework-agnostic: each builder returns a neutral CSS string (or a
 * number for opacity), or `undefined` when the effect is absent. The 3D scene
 * builder lives in {@link ./text-effects-3d}; the gradient/pattern text-fill
 * builder lives in {@link ./text-fill}. Reflection (`a:reflection`) is NOT a
 * CSS builder here: it renders as a mirrored-sibling wrapper, like a
 * shape/picture's, via {@link ./reflection}'s `getTextReflectionWrapperStyle`
 * (`-webkit-box-reflect` never rendered in Firefox at all).
 */
import type { TextStyle } from 'ooxml-core/pptx';
/** Build a CSS `text-shadow` value from text shadow properties. */
export declare function buildTextShadowCss(style: TextStyle): string | undefined;
/**
 * Build a CSS `box-shadow` value for a text run's inner shadow (`a:innerShdw`).
 *
 * `filter: drop-shadow(...)` (the pre-fix implementation) is ALWAYS an OUTER
 * shadow: it silhouettes the element's rendered alpha and paints the shadow
 * around the OUTSIDE of it, CSS's only inset primitive that also fragments
 * correctly per line for an inline element - `box-shadow: inset` - does. It
 * is a coarser approximation than a true per-glyph inset (it shades the run's
 * own line-fragment BOX, not each glyph's individual outline), but it is
 * unambiguously "inside" rather than a halo bleeding outward, which is what
 * `a:innerShdw` means (COM-verified against `audit-text` slide 14:
 * PowerPoint's "INNERSHDW" run shows a subtle shading tucked against the
 * inside of the letterforms, nothing bleeding past their edges, while the old
 * `drop-shadow` painted a diffuse blurred halo OUTSIDE every glyph). `inset`
 * on a plain (non-block) element still fragments per line box in every
 * evergreen browser, the same way `background`/`border` do, so this needs no
 * wrapper element and does not disturb line wrapping.
 */
export declare function buildTextInnerShadowCss(style: TextStyle): string | undefined;
/** Build a CSS `filter` for text blur effect (`a:blur`). */
export declare function buildTextBlurFilter(style: TextStyle): string | undefined;
/**
 * Build a CSS `filter` for a text run's soft edge (`a:softEdge`).
 *
 * `a:softEdge` was never parsed onto `TextStyle` before `textSoftEdgeRadius`
 * existed (see that field's doc comment), so this had no caller and a run's
 * soft edge silently did nothing. `blur()` is the same primitive `a:blur`
 * uses; the two are still kept as separate style fields (`a:blur` blurs the
 * whole run including its colour, `a:softEdge` only feathers the alpha edge),
 * but for a solid-filled run - the common case - the CSS result is the same
 * uniform edge blur, so this reuses the identical formula.
 */
export declare function buildTextSoftEdgeFilter(style: TextStyle): string | undefined;
/**
 * Build a CSS `filter` for text HSL modifications.
 * Maps OOXML hue/saturation/luminance adjustments to CSS filter functions.
 */
export declare function buildTextHslFilter(style: TextStyle): string | undefined;
/** Compute CSS opacity from text alpha modification effects. */
export declare function getTextAlphaOpacity(style: TextStyle): number | undefined;
/**
 * Build a CSS `filter` value for a text run's glow (`a:glow`).
 *
 * PowerPoint's glow grows the glyph by about 0.42 of its radius and then blurs
 * it (see `effect-profile.ts`); a single `drop-shadow()` only blurs, so it
 * paints a thin, pale cloud. Three equal `drop-shadow()`s chained (each shadows
 * the previous one's output) build the solid halo: mean abs diff outside the
 * glyphs against PowerPoint's export of an 80 pt bold run, 0.36 where the
 * 0.33/0.66/1.0 stack read 0.77.
 */
export declare function buildTextGlowFilter(style: TextStyle): string | undefined;
//# sourceMappingURL=text-effects.d.ts.map