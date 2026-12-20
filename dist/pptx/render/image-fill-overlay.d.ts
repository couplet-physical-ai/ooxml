/**
 * Blip `a:fillOverlay` compositing: an SVG `feFlood`/`feBlend`/`feComposite`
 * chain that paints the overlay's resolved paint over an image, using the
 * authored blend mode, clipped to the image's own alpha so transparent PNG
 * regions never pick up a colour bleed.
 *
 * Split out of `image-effects.ts` (already at the file-size ceiling) so the
 * fill-overlay compositing stays a focused, independently testable module;
 * `image-effects.ts` only wires the two exports below into its existing
 * `getImageFilterCss` / `getImageSvgFilters` aggregate functions.
 *
 * Three overlay paint shapes composite (whichever core resolved onto
 * `PptxImageEffects.fillOverlay`):
 *   - `resolvedColor` (plain `a:solidFill`) -> a flat `feFlood`.
 *   - `resolvedGradient` (`a:gradFill`) -> an SVG paint server
 *     (`<linearGradient>`/`<radialGradient>`) rasterised into a self-contained
 *     `feImage` data URI sized to the element's own box.
 *   - `resolvedPattern` (`a:pattFill`) -> the same preset-pattern tile
 *     `fill-style.ts` already builds for CSS pattern fills, rasterised via
 *     `feImage` + `feTile` so it repeats across the element.
 * A picture overlay fill resolves to none of the three and is skipped here;
 * its raw XML still round-trips losslessly via `fillRawXml`.
 *
 * @module render/image-fill-overlay
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** Stable SVG filter ID for a blip fill-overlay effect on an element. */
export declare function getImageFillOverlayFilterId(elementId: string): string;
/**
 * Whether an element has a fill-overlay effect this module can composite
 * (i.e. core resolved the overlay to a colour, gradient, or preset pattern).
 */
export declare function hasImageFillOverlayEffect(element: PptxElement): boolean;
/**
 * Fill-overlay SVG filter for an image element.
 *
 * @returns The filter `id`, its `cssReference` (`url(#id)`), and the inner
 *          `filterMarkup`, or `undefined` when there is no resolved overlay
 *          colour to composite.
 */
export declare function getImageFillOverlayFilter(element: PptxElement, elementId?: string): {
    id: string;
    cssReference: string;
    filterMarkup: string;
} | undefined;
//# sourceMappingURL=image-fill-overlay.d.ts.map