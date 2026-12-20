import type { PptxElement, PptxImageEffects } from 'ooxml-core/pptx';
/**
 * Image-effects composable  -  Vue port of the React `viewer/utils` image-effect
 * layer (`shape-visual-effects.ts`, `duotone-effects.ts`,
 * `shape-visual-filters.tsx`, `artistic-effects.tsx`).
 *
 * It maps the parsed OOXML {@link PptxImageEffects} on a `picture`/`image`
 * element to:
 *   - a CSS `filter:` string (brightness/contrast/saturate/grayscale/blur and
 *     CSS-only artistic approximations), and
 *   - any inline SVG `<filter>` definitions (duotone, advanced alpha primitives,
 *     complex artistic effects) referenced from that CSS string via `url(#id)`.
 *
 * Every function here is pure and unit-testable without mounting a component.
 * The integrator binds the returned CSS `filter` onto the `<img>` and injects
 * the SVG `<filter>` markup once per element (see module docs at bottom).
 *
 * Precedence, unit conversions, and filter IDs intentionally mirror the React
 * implementation so the two bindings render identically.
 */
/** An inline SVG `<filter>` definition to inject so a `url(#id)` reference resolves. */
export interface ImageSvgFilterDefinition {
    /** The `id` attribute of the `<filter>` (matches the `url(#id)` reference). */
    id: string;
    /**
     * Inner markup of the `<filter>` element (the `<fe*>` primitives only).
     * Wrap it in `<svg width="0" height="0"><defs><filter id=…>…</filter></defs></svg>`.
     */
    markup: string;
}
/** Aggregate result of {@link getComputedImageStyle}. */
export interface ComputedImageStyle {
    /** CSS `filter` value, or `undefined` when the element has no image effects. */
    filter?: string;
    /** Overall opacity (0–1) derived from `alphaModFix`, or `undefined`. */
    opacity?: number;
    /** SVG `<filter>` defs that must be injected for the CSS `url(#…)` refs to resolve. */
    svgFilters: ImageSvgFilterDefinition[];
}
/** Stable SVG filter ID for a duotone effect on an element. */
export declare function getImageDuotoneFilterId(elementId: string): string;
/** Stable SVG filter ID for the advanced-alpha / colour primitives filter. */
export declare function getImageAlphaFilterId(elementId: string): string;
/** Stable SVG filter ID for a complex artistic effect on an element. */
export declare function getArtisticFilterId(elementId: string): string;
/**
 * Whether an element's artistic effect has to be drawn by us.
 *
 * PowerPoint applies an artistic effect DESTRUCTIVELY: the bitmap the picture
 * points at already carries the effect, and the `a14` blip extension we parse it
 * from only records the settings (next to the pristine original, kept as a
 * `.wdp` HD Photo part) so the effect can be re-edited. Verified against
 * PowerPoint COM: exporting a slide with and without that extension produces a
 * byte-identical render. Core therefore records the baked effect's name in
 * `artisticPrerenderedEffect`, and only an effect that differs from it (i.e. one
 * chosen in this library's own inspector) is rendered here.
 */
export declare function isArtisticEffectRendered(effects: PptxImageEffects | undefined): effects is PptxImageEffects & {
    artisticEffect: string;
};
/** Whether an artistic effect name needs an inline SVG `<filter>` (vs pure CSS). */
export declare function needsSvgArtisticFilter(effectName: string | undefined): boolean;
/**
 * Returns true when the element has any blip-side alpha primitive or advanced
 * colour effect that CSS filters can't express (alphaInv, alphaCeiling,
 * alphaFloor, alphaRepl, alphaBiLevel, biLevel, lum, hsl with sat, tint,
 * clrRepl, alphaMod). Brightness/contrast/saturation/grayscale/duotone are
 * still handled via CSS filters in {@link getImageFilterCss}.
 *
 * `alphaModFix` is deliberately NOT part of this predicate even though it is
 * an alpha primitive: it always has an exact, simpler CSS representation
 * (plain `opacity`, computed by {@link getImageEffectsOpacity}), so it never
 * needs to route through the `imgalpha-<id>` SVG filter this predicate gates.
 * CSS `opacity` is applied by the browser as a final compositing step AFTER
 * any `filter`, so it multiplies correctly with whatever this predicate's
 * other primitives already do to the image's alpha channel; folding
 * alphaModFix into the SVG filter as well would apply it a second time (see
 * `getComputedImageStyle`'s "applies alphaModFix exactly once" tests, and
 * GitHub issue #286, where a 15% alphaModFix rendered at ~2% because both the
 * filter and `opacity` carried the same 0.15 multiplier).
 */
export declare function hasAdvancedImageAlphaEffects(element: PptxElement): boolean;
/**
 * Build the CSS `filter:` string for an element's image effects.
 *
 * Mirrors React's `getImageEffectsFilter`: brightness/contrast/saturate are
 * OOXML hundredths-of-percent → CSS multipliers; grayscale → `grayscale(100%)`;
 * duotone / advanced-alpha / complex-artistic effects append a `url(#id)`
 * reference to an SVG `<filter>` that {@link getImageSvgFilters} produces.
 *
 * @param element The slide element (must be `picture`/`image` to yield a value).
 * @param options `excludeDuotone` skips the duotone `url(#…)` ref (e.g. when a
 *                canvas path handles duotone instead).
 * @returns The CSS filter value, or `undefined` when there are no effects.
 */
export declare function getImageFilterCss(element: PptxElement, options?: {
    excludeDuotone?: boolean;
}): string | undefined;
/**
 * Legacy alias of {@link getImageFilterCss}, preserved for the React
 * `shape-visual-effects` shim whose public symbol was `getImageEffectsFilter`.
 */
export declare const getImageEffectsFilter: typeof getImageFilterCss;
/** CSS-only approximations for the simpler artistic effects. */
/**
 * Extract overall image opacity from the `alphaModFix` effect.
 * Returns a 0–1 value for CSS `opacity`, or `undefined` if not set.
 *
 * This is the ONLY place `alphaModFix` is applied: `getImageFilterCss` /
 * `hasAdvancedImageAlphaEffects` deliberately never fold it into the
 * `imgalpha-<id>` SVG filter (even when that filter is built for OTHER
 * primitives, e.g. `biLevel`), so combining `alphaModFix` with any other
 * advanced alpha effect still applies the alpha multiply exactly once: once
 * as this CSS `opacity`, composing on top of whatever the filter did.
 */
export declare function getImageEffectsOpacity(element: PptxElement): number | undefined;
/**
 * High-fidelity duotone SVG filter for an image element.
 *
 * @returns The filter `id`, the matching `cssReference` (`url(#id)`), and the
 *          inner `filterMarkup` to inject  -  or `undefined` when the element has
 *          no duotone effect.
 */
export declare function getDuotoneImageFilter(element: PptxElement, elementId?: string): {
    id: string;
    cssReference: string;
    filterMarkup: string;
} | undefined;
/**
 * Advanced alpha / colour primitives SVG filter for an image element.
 *
 * @returns The filter `id`, its `cssReference`, and the inner `filterMarkup`,
 *          or `undefined` when no advanced primitives apply.
 */
export declare function getImageAlphaFilter(element: PptxElement, elementId?: string): {
    id: string;
    cssReference: string;
    filterMarkup: string;
} | undefined;
/**
 * Complex artistic SVG filter for an image element.
 *
 * @returns The filter `id`, its `cssReference`, and the inner `filterMarkup`,
 *          or `undefined` when the element's artistic effect (if any) is handled
 *          via CSS rather than an SVG filter.
 */
export declare function getArtisticImageFilter(element: PptxElement, elementId?: string): {
    id: string;
    cssReference: string;
    filterMarkup: string;
} | undefined;
/**
 * Collect every SVG `<filter>` definition an element's image effects require
 * (duotone, advanced alpha, complex artistic) in the same order their `url(#…)`
 * references are appended in {@link getImageFilterCss}.
 */
export declare function getImageSvgFilters(element: PptxElement): ImageSvgFilterDefinition[];
/**
 * Aggregate computed style for an image element's effects: the CSS `filter`
 * string, an optional `opacity`, and the SVG `<filter>` defs to inject so the
 * `url(#…)` references in `filter` resolve.
 *
 * Returns empty/undefined fields for non-image elements or elements with no
 * effects, so it is always safe to spread onto an `<img>`.
 */
export declare function getComputedImageStyle(element: PptxElement): ComputedImageStyle;
//# sourceMappingURL=image-effects.d.ts.map