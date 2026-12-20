/**
 * Visual effects composable  -  pure CSS computation for OOXML shape/image effects.
 *
 * Mirrors the React `pptx-viewer` effect layer (shape-visual-style.ts +
 * color-core.ts + effect-dag-filters.ts) without any React/Vue runtime
 * dependency. Everything here is a pure function so it can be unit-tested
 * without mounting a component, then wired into `element-style.ts` /
 * `ElementRenderer.vue` by the integrator.
 *
 * It covers, for shapes/connectors/images:
 *  - **Outer shadow**       → CSS `box-shadow`
 *  - **Inner shadow**       → CSS `inset` `box-shadow`
 *  - **Multi-layer shadow** → comma-joined `box-shadow` (from `shadows[]`)
 *  - **Outer glow**         → CSS `filter: drop-shadow(...)` (simple path) and
 *                             optional layered `box-shadow` (high-fidelity path)
 *  - **Soft edges / blur**  → CSS `filter: blur(...)`
 *  - **Reflection**         → a mirrored sibling's wrapper style (`reflection.ts`)
 *  - **Effect DAG**         → CSS `filter` (grayscale/biLevel/lum/hsl/tint…),
 *                             `opacity`, `mix-blend-mode`, + optional duotone
 *                             `<filter>` SVG markup (high-fidelity path)
 *
 * Units/precedence match the React implementation: spatial values are already
 * in px on `ShapeStyle` (pre-converted from EMU by core), angles are degrees,
 * alpha is 0–1. The EMU constants are re-exported from core for callers that
 * need to convert raw values themselves.
 *
 * @module viewer/composables/visual-effects
 */
import type { PptxElement, ShapeStyle } from 'ooxml-core/pptx';
import type { ReflectionWrapperStyle } from './reflection.js';
import { escapeSvgAttr } from './svg-attr-escape.js';
import type { SvgFilterDefinition } from './svg-filter-definition.js';
export { escapeSvgAttr };
/**
 * Geometry context enabling the `a:outerShdw/@rotWithShape=false` correction
 * in {@link getOuterShadowCss}: the element's own rotation, so the shadow
 * angle can be counter-rotated to stay fixed in page space. Mirrors
 * {@link GradientRenderContext} in `fill-style.ts`, which applies the same
 * correction to `a:gradFill/@rotWithShape`.
 */
export interface ShadowRenderContext {
    /** Element rotation in degrees (`PptxElementBase.rotation`). */
    rotation?: number;
}
/**
 * Build a CSS `box-shadow` value from the single outer-shadow properties on a
 * {@link ShapeStyle}. Supports both angle/distance and direct x/y offset modes.
 * Returns `undefined` when no shadow colour is defined.
 *
 * When `style.shadowRotateWithShape` is explicitly `false` (`a:outerShdw
 * /@rotWithShape="0"`) and `context.rotation` is supplied, the shadow angle is
 * counter-rotated by the element's own rotation so the shadow stays fixed in
 * page space instead of spinning with the (CSS-transformed) shape - the same
 * correction {@link adjustLinearGradientAngle} in `fill-style.ts` applies to
 * `a:gradFill/@rotWithShape`. The default (`true`/unset) needs no correction:
 * a `box-shadow` already rotates for free with the element's own `transform`.
 */
export declare function getOuterShadowCss(style: ShapeStyle | undefined, context?: ShadowRenderContext): string | undefined;
/**
 * Build pixel-composited outer shadows for images, text and groups.
 *
 * `box-shadow` follows the rectangular element box; PowerPoint shadows the
 * already-composited pixels. CSS `drop-shadow()` has those semantics.
 */
export declare function getCompositeOuterShadowFilterCss(style: ShapeStyle | undefined, context?: ShadowRenderContext): string | undefined;
/**
 * Build a CSS `inset` `box-shadow` value from the inner-shadow properties on a
 * {@link ShapeStyle}. Returns `undefined` when no inner-shadow colour is set.
 */
export declare function getInnerShadowCss(style: ShapeStyle | undefined): string | undefined;
/**
 * Build a comma-joined CSS `box-shadow` string for all layers in the `shadows`
 * array (PowerPoint compound outer shadows). Returns `undefined` when empty.
 */
export declare function getMultiLayerShadowCss(style: ShapeStyle | undefined): string | undefined;
/**
 * Build a high-fidelity layered `box-shadow` for a glow effect (3 concentric
 * shadows at increasing radius / decreasing opacity). This supplements the
 * filter-based glow from {@link getEffectFilterCss}. Returns `undefined` when
 * no glow is configured.
 */
export declare function getGlowBoxShadowCss(color: string | undefined, radius: number | undefined, opacity: number | undefined): string | undefined;
/**
 * Combine outer-shadow, multi-layer shadow, inner-shadow and (optionally) the
 * layered glow into a single CSS `box-shadow` value, with the same precedence
 * as the React `getShapeVisualStyle`:
 *   multi-layer (if any) **else** single outer-shadow, then inner-shadow,
 *   then layered glow.
 *
 * @returns A `box-shadow` value string, or `undefined` if nothing applies.
 */
export declare function getBoxShadowCss(style: ShapeStyle | undefined, options?: {
    includeGlow?: boolean;
    includeOuter?: boolean;
    includeInner?: boolean;
}, context?: ShadowRenderContext): string | undefined;
/** Alias of {@link getOuterShadowCss} (React `buildShadowCssFromShapeStyle`). */
export declare const buildShadowCssFromShapeStyle: typeof getOuterShadowCss;
/** Alias of {@link getInnerShadowCss} (React `buildInnerShadowCssFromShapeStyle`). */
export declare const buildInnerShadowCssFromShapeStyle: typeof getInnerShadowCss;
/** Alias of {@link getMultiLayerShadowCss} (React `buildMultiLayerShadowCss`). */
export declare const buildMultiLayerShadowCss: typeof getMultiLayerShadowCss;
/** Alias of {@link getGlowBoxShadowCss} (React `buildGlowBoxShadow`). */
export declare const buildGlowBoxShadow: typeof getGlowBoxShadowCss;
/** Resolved parameters for a line-level (`a:ln`) outer shadow. */
export interface LineShadowParams {
    offsetX: number;
    offsetY: number;
    blur: number;
    color: string;
    opacity: number;
}
/**
 * Resolve the line-level shadow (`a:ln/a:effectLst/a:outerShdw`) parameters from
 * a {@link ShapeStyle}, applying PowerPoint's defaults for any missing values.
 * Returns `undefined` when no line shadow colour is defined, so callers can gate
 * on it. Feeds both the CSS box-shadow ({@link getLineShadowCss}) and the SVG
 * `feDropShadow` used to shadow connector strokes.
 */
export declare function getLineShadowParams(style: ShapeStyle | undefined): LineShadowParams | undefined;
/**
 * Build a CSS `box-shadow` value for a line-level shadow. Returns `undefined`
 * when no line shadow is defined. Mirrors React's `buildLineShadowCss`.
 */
export declare function getLineShadowCss(style: ShapeStyle | undefined): string | undefined;
/**
 * Build a CSS `filter` value for a line-level glow (`a:ln/a:effectLst/a:glow`).
 * Returns `undefined` when no line glow is defined. Mirrors React's
 * `buildLineGlowFilter`.
 */
export declare function getLineGlowFilterCss(style: ShapeStyle | undefined): string | undefined;
/** Alias of {@link getLineShadowCss} (React `buildLineShadowCss`). */
export declare const buildLineShadowCss: typeof getLineShadowCss;
/** Alias of {@link getLineGlowFilterCss} (React `buildLineGlowFilter`). */
export declare const buildLineGlowFilter: typeof getLineGlowFilterCss;
/**
 * Map effect-DAG properties on a {@link ShapeStyle} to CSS `filter` functions.
 * Ported verbatim from the React `getEffectDagCssFilter`. Returns `undefined`
 * when no DAG filters apply.
 *
 * @param style     - The shape style carrying the `dag*` fields.
 * @param elementId - Element ID, used only for the duotone `url(#…)` reference.
 */
export declare function getEffectDagCssFilter(style: ShapeStyle | undefined, elementId?: string): string | undefined;
/**
 * Legacy alias of {@link getEffectDagCssFilter}, preserved for the React
 * `effect-dag-filters` shim.
 */
export declare const getEffectDagFilter: typeof getEffectDagCssFilter;
/**
 * Whether a {@link ShapeStyle} carries any active effect-DAG property. Useful
 * for short-circuiting rendering logic when no DAG effects apply.
 */
export declare function hasEffectDagProperties(style: ShapeStyle | undefined): boolean;
/**
 * Build the CSS `filter` value for the "simple" effect path of a shape/image
 * {@link ShapeStyle}: outer glow (`drop-shadow`), soft edges (`blur`),
 * standalone blur (`blur`), and effect-DAG adjustments.
 *
 * Mirrors the `filterParts` assembly in the React `getShapeVisualStyle`.
 * Returns `undefined` when no filter applies.
 *
 * @param style     - The shape style.
 * @param elementId - Element ID, forwarded to the DAG duotone reference.
 */
export declare function getEffectFilterCss(style: ShapeStyle | undefined, elementId?: string, options?: {
    glow?: boolean;
}): string | undefined;
/** Extract CSS `opacity` (0–1) from `dagAlphaModFix`, or `undefined`. */
export declare function getEffectDagOpacity(style: ShapeStyle | undefined): number | undefined;
/** Map `dagFillOverlayBlend` to a CSS `mix-blend-mode`, or `undefined`. */
export declare function getEffectDagBlendMode(blend: ShapeStyle['dagFillOverlayBlend']): string | undefined;
/**
 * A fill-overlay tint layer: the overlay {@link https://developer.mozilla.org/en-US/docs/Web/CSS/color colour}
 * (an `rgba()` string carrying the overlay's alpha) plus the `mix-blend-mode`
 * used to composite it over the element. Unlike the whole-element
 * {@link getEffectDagBlendMode} proxy, this describes a *separate* coloured
 * layer the integrator should paint on top of the element (e.g. an absolutely
 * positioned pseudo-element / child), so the tint colour is actually rendered.
 */
export interface FillOverlayCss {
    /** Overlay colour as an `rgba()`/hex string (already includes opacity). */
    color: string;
    /** `mix-blend-mode` for the overlay layer (`normal` for the `over` blend). */
    blendMode: string;
}
/**
 * Resolve the DAG fill-overlay tint layer from a {@link ShapeStyle}. Returns
 * `undefined` when no overlay colour was parsed. The `over` blend maps to
 * `normal` (an opaque tint), the others to their `mix-blend-mode` equivalents.
 */
export declare function getEffectDagFillOverlay(style: ShapeStyle | undefined): FillOverlayCss | undefined;
/**
 * Resolve a DIRECT `a:effectLst/a:fillOverlay` (D1-G3: CT_EffectList
 * §20.1.8.24 lists it as a legal sibling of shadow/glow/blur, not only inside
 * `a:effectDag`) into the same {@link FillOverlayCss} shape as
 * {@link getEffectDagFillOverlay}, so both render through one integrator path.
 * Kept in separate `shapeFillOverlay*` fields (see `ShapeStyle`) since the two
 * forms come from different XML locations and could theoretically both be
 * present.
 */
export declare function getShapeFillOverlay(style: ShapeStyle | undefined): FillOverlayCss | undefined;
/** Stable SVG filter id for a DAG duotone effect on a given element. */
export declare function getDuotoneFilterId(elementId: string): string;
export type { SvgFilterDefinition } from './svg-filter-definition.js';
/**
 * Build the duotone `<filter>` markup (BT.709 grayscale → linear ramp between
 * two colours) for the high-fidelity DAG path. Returns `undefined` when the
 * style has no `dagDuotone`.
 *
 * Inject `filterMarkup` once into an SVG `<defs>` and apply `cssReference` as
 * the element's `filter` (or append it to {@link getEffectFilterCss}'s result).
 */
export declare function getDuotoneSvgFilter(style: ShapeStyle | undefined, elementId: string): SvgFilterDefinition | undefined;
/** Stable SVG filter id for a soft-edge feather on a given element. */
export declare function getSoftEdgeFilterId(elementId: string): string;
/**
 * Build the soft-edge `<filter>` markup that feathers only the shape's alpha
 * edge, leaving the interior fill/text sharp. It erodes `SourceAlpha` inward
 * (matching PowerPoint's own soft-edge distance, see
 * {@link SOFT_EDGE_ERODE_FACTOR}), blurs that eroded alpha, and composites
 * the original `SourceGraphic` back *into* the result (`operator="in"`), so
 * the boundary fades from transparent (at the authored edge) to opaque
 * (further inward) while interior pixels keep full opacity and no blur.
 *
 * Inject `filterMarkup` once into an SVG `<defs>` (or a hidden `<svg>`) and
 * apply `cssReference` (already emitted by {@link getEffectFilterCss} when an
 * element id is supplied). Returns `undefined` when no soft edge is configured.
 */
export declare function getSoftEdgeSvgFilter(style: ShapeStyle | undefined, elementId: string): SvgFilterDefinition | undefined;
/**
 * The `<filter>` markup a shape's effect filters need, as one definition: the
 * soft-edge feather and the silhouette shadow / glow filter. A binding injects
 * `filterMarkup` once next to the element (a hidden `<svg><defs>`); the
 * `filter` that references them is already on the container.
 */
export declare function getShapeEffectFilterDefs(element: PptxElement): SvgFilterDefinition | undefined;
/**
 * Build a self-contained, hidden `<svg>` wrapper containing a duotone
 * `<filter>` (BT.709 grayscale → linear two-colour ramp), suitable for direct
 * injection into the DOM in non-React contexts (tests, SSR, string templates).
 *
 * Unlike {@link getDuotoneSvgFilter} (which returns just the `<filter>` markup),
 * this wraps the filter in `<svg width="0" height="0" …>` so the returned
 * string can be inserted as-is. Mirrors React's `getDuotoneSvgFilterMarkup`.
 *
 * @param filterId - The `<filter>` element id.
 * @param color1   - Shadow colour (hex).
 * @param color2   - Highlight colour (hex).
 */
export declare function getDuotoneSvgFilterMarkup(filterId: string, color1: string, color2: string): string;
/**
 * The full set of CSS effect properties for a shape/image element, ready to be
 * spread onto a Vue `CSSProperties`-style object by the integrator. Every field
 * is optional and omitted when the corresponding effect is absent.
 */
export interface ComputedEffectStyle {
    /** Combined outer/inner/multi-layer/glow `box-shadow`. */
    boxShadow?: string;
    /** Combined glow/soft-edge/blur/DAG `filter`. */
    filter?: string;
    /**
     * Reflection wrapper style (see `reflection.ts`'s `getReflectionWrapperStyle`)
     * for a mirrored sibling node the integrator renders just below the
     * element, painted with the SAME resolved fill/image content. Cross-browser
     * (unlike the `-webkit-box-reflect` this replaced), and expresses
     * `@sx`/`@sy`/`@kx`/`@ky`/`@rot`/`@fadeDir`/`@algn`.
     */
    reflection?: ReflectionWrapperStyle;
    /** Overall `opacity` from `dagAlphaModFix`. */
    opacity?: number;
    /**
     * `mix-blend-mode` from `dagFillOverlayBlend`. Only emitted for the legacy
     * blend-only case (no overlay colour parsed); when {@link fillOverlay} is
     * present the blend rides on that overlay layer instead.
     */
    mixBlendMode?: string;
    /**
     * DAG fill-overlay tint layer (colour + blend mode). The integrator should
     * paint this as a separate blended layer over the element (an absolutely
     * positioned pseudo-element / child), rather than blending the whole element.
     */
    fillOverlay?: FillOverlayCss;
    /**
     * `true` when a blur effect has `@grow` set: the element must render with
     * `overflow: visible` (and ideally grown bounds) so the blur halo is not
     * clipped at the element box.
     */
    overflowVisible?: boolean;
}
/**
 * Compute every CSS effect property for an element in one call. The element is
 * used to read `shapeStyle`, the element id (for DAG filter refs), and the
 * height (for reflection fade length). Image effects (`imageEffects`) are NOT
 * handled here  -  see {@link hasImageEffects} and the React `image-effects` /
 * `shape-visual-effects` modules (deferred, see return notes).
 *
 * @returns A {@link ComputedEffectStyle}; all-undefined when no effects apply.
 */
/**
 * The `ShapeStyle` {@link getComputedEffectStyle} reads effects from: a shape
 * / image / text / connector's own `shapeStyle`, or a group's
 * `groupEffectStyle` (the SAME `p:grpSpPr` extraction, kept for shadow / glow
 * / soft-edge / reflection even when the group has no fill of its own - see
 * that field's doc on `GroupPptxElement`).
 *
 * Exported so a binding's soft-edge `<filter>` injection - which needs the
 * raw `ShapeStyle` to call {@link getSoftEdgeSvgFilter}, not just the
 * aggregated `ComputedEffectStyle` - can find the exact same style
 * `getComputedEffectStyle` used, for a group as much as for a shape. Every
 * binding had its own copy of the `hasShapeProperties(...) ? el.shapeStyle :
 * undefined` ternary and none of them accounted for a group, which is why a
 * group's own `a:softEdge` filter reference resolved to nothing.
 */
export declare function getEffectStyleSource(element: PptxElement): ShapeStyle | undefined;
export declare function getComputedEffectStyle(element: PptxElement, options?: {
    includeGlowBoxShadow?: boolean;
}): ComputedEffectStyle;
/** Whether an element carries any (recolour/artistic) image effects. */
export declare function hasImageEffects(element: PptxElement): boolean;
//# sourceMappingURL=visual-effects.d.ts.map