/**
 * Shape-following outer shadow and glow.
 *
 * A rectangle (or an ellipse / round rectangle, whose `border-radius` is part of
 * its own box) paints its outer shadow and glow as `box-shadow`. Every other
 * preset, and every custom geometry, paints its fill as a CSS `clip-path` on the
 * same element, and `clip-path` is applied AFTER `filter` and `box-shadow`, so
 * it removed the shadow and the glow along with the corners of the box. A shape
 * with no fill was worse: its `box-shadow` is the shadow of the invisible box,
 * where PowerPoint shadows only the outline.
 *
 * Such a shape now paints like this:
 *
 * - the container loses its clip-path (the geometry cascade answers `none`),
 * - the fill is painted by the per-sub-path SVG overlay (`subpath-fill-overlay`),
 *   which is clipped by nothing,
 * - the outer shadow and the glow are ONE SVG `<filter>` on the container
 *   (`filter: url(#shape-fx-<id>)`) computed from the painted alpha: fill,
 *   outline and text together, so they follow the silhouette and a hollow shape
 *   shadows its outline only.
 *
 * The profiles are the rectangle's (`effect-profile.ts`): a shadow is a Gaussian
 * of deviation `0.327 * blurRad`; a glow is the silhouette grown by `0.417 * rad`
 * (a ring of offset copies, since `feMorphology` is a square kernel and would
 * grow diagonal edges by 1.41x) and blurred with deviation `rad / 6`.
 *
 * Only shapes whose other paint stays out of the way qualify: the container's
 * `box-shadow` must carry nothing else (no inner shadow, no line shadow, no 3-D
 * bevel) and the fill must be one the overlay can paint (a solid colour or none).
 *
 * @module render/silhouette-effects
 */
import type { PptxElement, ShapeStyle } from 'ooxml-core/pptx';
/** One outer shadow layer, in the units of the box-shadow it replaces. */
export interface SilhouetteShadowLayer {
    readonly offsetX: number;
    readonly offsetY: number;
    /** The CSS blur length (twice the Gaussian's deviation). */
    readonly blur: number;
    /** `#RRGGBB`. */
    readonly color: string;
    readonly opacity: number;
}
/** A glow: the silhouette grown by `spread` then blurred by `blur` (a CSS length). */
export interface SilhouetteGlow {
    readonly spread: number;
    readonly blur: number;
    readonly color: string;
    readonly opacity: number;
}
/** An inner shadow: the offset points to the edge it hugs (as in PowerPoint). */
export interface SilhouetteInnerShadow {
    readonly offsetX: number;
    readonly offsetY: number;
    /** The CSS blur length (twice the Gaussian's deviation). */
    readonly blur: number;
    readonly color: string;
    readonly opacity: number;
}
/** The effects a silhouette filter paints. */
export interface SilhouetteEffectParams {
    readonly shadows: readonly SilhouetteShadowLayer[];
    readonly glow?: SilhouetteGlow;
    readonly inner?: SilhouetteInnerShadow;
}
/** What a binding needs to apply the effects of one shape. */
export interface SilhouetteEffects {
    readonly filterId: string;
    /** The `filter` value that applies it. */
    readonly cssReference: string;
    /** The `<filter>` markup, to inject next to the soft-edge filter. */
    readonly filterMarkup: string;
    /** The filter also paints the inner shadow, so the box-shadow must not. */
    readonly paintsInnerShadow: boolean;
}
/** The id of the filter a shape's silhouette effects are painted with. */
export declare function getSilhouetteFilterId(elementId: string): string;
/**
 * The outer shadow layers of a style, exactly as the `box-shadow` path resolves
 * them (`getOuterShadowCss` / `getMultiLayerShadowCss`).
 */
export declare function resolveOuterShadowLayers(style: ShapeStyle, rotation: number | undefined): SilhouetteShadowLayer[];
/** The glow of a style as dilation and blur lengths, or `undefined`. */
export declare function resolveGlow(style: ShapeStyle): SilhouetteGlow | undefined;
/** The inner shadow of a style, with the numbers `getInnerShadowCss` uses. */
export declare function resolveInnerShadow(style: ShapeStyle): SilhouetteInnerShadow | undefined;
/** The effect parameters of a shape that paints them as a silhouette, or `undefined`. */
export declare function getSilhouetteEffectParams(element: PptxElement): SilhouetteEffectParams | undefined;
/** Which end of a morph a layer belongs to; its opacity follows `--pptx-morph-p`. */
export type SilhouetteMorphSide = 'out' | 'in';
/** The custom property carrying a morph's eased progress (see `silhouette-morph`). */
export declare const MORPH_PROGRESS_VAR = "--pptx-morph-p";
/**
 * The `<filter>` markup that paints `params` around an element of `width` x
 * `height`. With `outgoing`, the effects of the other end of a morph are
 * painted too, dissolving out as `params` dissolve in (see `silhouette-morph`).
 */
export declare function buildSilhouetteFilterMarkup(filterId: string, width: number, height: number, params: SilhouetteEffectParams, outgoing?: SilhouetteEffectParams): string;
/**
 * The silhouette effects of a shape, or `undefined` when its shadow and glow
 * ride on its `box-shadow` as before.
 */
export declare function getSilhouetteEffects(element: PptxElement): SilhouetteEffects | undefined;
/**
 * Whether the fill of a shape with silhouette effects is painted by the SVG
 * overlay: it was clipped by a clip-path, and has a fill to paint.
 */
export declare function silhouetteFillsOverlay(element: PptxElement): boolean;
/**
 * Whether the fill of a shape with silhouette effects is a CSS background on a
 * clipped child layer (`silhouette-fill-layer`): a gradient, pattern or picture
 * fill, which an SVG path cannot paint. The clip applies to the layer before the
 * container's filter, so the filter still sees the silhouette.
 */
export declare function silhouetteFillsLayer(element: PptxElement): boolean;
/** Whether a shape paints its outer shadow and glow as a silhouette. */
export declare function usesSilhouetteEffects(element: PptxElement): boolean;
//# sourceMappingURL=silhouette-effects.d.ts.map