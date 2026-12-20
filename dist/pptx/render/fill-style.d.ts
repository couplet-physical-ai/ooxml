import type { PptxElement, PptxThemeColorRef, ShapeStyle } from 'ooxml-core/pptx';
export { clampUnitInterval, colorWithOpacity, hexToRgbChannels, normalizeHexColor, } from 'ooxml-core/color';
/**
 * Clamps an image crop value (fractional, roughly -1..1) to a safe magnitude
 * while preserving sign. Returns 0 for non-finite or missing values, and caps
 * the magnitude at 0.95 to prevent the image from being fully cropped away.
 *
 * A negative value is a legitimate `a:srcRect` outward crop (PowerPoint pads
 * the image inside its frame rather than cropping it, e.g. a photo smaller
 * than its placeholder), so the sign must survive here the same way it does
 * for the sibling `a:fillRect` insets (issue #132); dropping it via
 * `Math.max(0, ...)` silently turned every negative inset into "no crop".
 */
export declare function clampCropValue(value: number | undefined): number;
/**
 * Creates a detached copy of a `Uint8Array` as an `ArrayBuffer`. Useful for
 * transferring binary data without shared-memory side-effects.
 */
export declare function createArrayBufferCopy(bytes: Uint8Array): ArrayBuffer;
/**
 * `colorRef` carries the stop's theme identity through sanitisation (see
 * {@link ShapeStyle.fillGradientStops}'s own `colorRef` field) so a gradient
 * stop picker can highlight the matching theme swatch and a theme swap can
 * re-resolve the stop, same as the shape's own {@link ShapeStyle.fillColorRef}.
 */
type SanitizedStop = {
    color: string;
    position: number;
    opacity?: number;
    colorRef?: PptxThemeColorRef;
};
/**
 * Validates, normalizes, and sorts an array of gradient stops. Filters out
 * invalid entries (missing color/position), clamps positions to 0-100,
 * normalizes colours, and sorts by ascending position.
 */
export declare function sanitizeGradientStops(stops: ShapeStyle['fillGradientStops'] | undefined): SanitizedStop[];
/**
 * Converts an OOXML gradient angle to the equivalent CSS `linear-gradient()`
 * angle, normalised to [0, 360).
 *
 * `a:lin/@ang` is measured clockwise from the positive x-axis (`ang="0"` runs
 * left to right) whereas CSS measures clockwise from "to top" (`0deg` runs
 * bottom to top), so the two sit a quarter turn apart. Feeding an OOXML angle
 * straight into a CSS gradient renders the fill rotated 90 degrees.
 *
 * The parser stores `ShapeStyle.fillGradientAngle` in plain OOXML degrees; when
 * `alreadyDegrees` is false the input is treated as raw 60000ths of a degree.
 */
export declare function convertOoxmlAngleToCss(ooxmlAngle: number, alreadyDegrees?: boolean): number;
/**
 * Converts a single gradient stop to a CSS gradient color-stop string,
 * applying opacity via `rgba()` when present.
 */
export declare function toCssGradientStop(stop: SanitizedStop): string;
/**
 * Computes the gradient center (as percentages) from a fillToRect and an
 * optional focalPoint offset.
 *
 * The fillToRect defines an inner rectangle; the gradient center defaults to
 * the center of that rectangle. When a focalPoint is also provided, it offsets
 * the center within the fillToRect bounds (averaged to avoid extreme shifts).
 */
export declare function computeGradientCenter(fillToRect?: ShapeStyle['fillGradientFillToRect'], focalPoint?: ShapeStyle['fillGradientFocalPoint']): {
    cx: number;
    cy: number;
};
/**
 * Builds a CSS radial-gradient for `path="circle"` gradients.
 *
 * The explicit-size form is written as `ellipse R% R%`, never `circle R%`: CSS
 * only accepts a **length** as a circle's radius, so `radial-gradient(circle
 * 100% at 0% 0%, …)` is invalid and the browser drops the entire declaration -
 * the shape then renders with no fill at all. `ellipse R% R%` is also the more
 * faithful reading: OOXML measures a path gradient in the shape's own unit
 * square, so a "circle" is stretched to a non-square box exactly the way
 * percentage semi-axes are (identical to a circle when the shape is square).
 */
export declare function buildCirclePathGradient(stops: SanitizedStop[], focalPoint?: ShapeStyle['fillGradientFocalPoint'], fillToRect?: ShapeStyle['fillGradientFillToRect'], bounds?: {
    width?: number;
    height?: number;
}): string;
/**
 * Builds the CSS `background-image` value for `path="rect"` gradients.
 *
 * PowerPoint shades a rect path gradient toward the shape's own bounding
 * rectangle: its isolines are concentric rectangles with square corners (a
 * Chebyshev distance field), not circles or ellipses. SVG/CSS have no native
 * "rectangular radial gradient" primitive, so this renders the true field
 * directly as a small stack of nested `<rect>` bands inside a self-contained
 * SVG data URI (see `path-gradient-rect.ts` for the full reasoning), rather
 * than approximating it as a single ellipse. Pair the result with
 * `background-size: 100% 100%` and `background-repeat: no-repeat` so the
 * normalised markup stretches to the shape's real box (done for callers by
 * `resolveComputedFill` below).
 */
export declare function buildRectPathGradient(stops: SanitizedStop[], focalPoint?: ShapeStyle['fillGradientFocalPoint'], fillToRect?: ShapeStyle['fillGradientFillToRect']): string;
/** Builds a CSS gradient approximation for `path="shape"` gradients. */
export declare function buildShapePathGradient(stops: SanitizedStop[], focalPoint?: ShapeStyle['fillGradientFocalPoint'], fillToRect?: ShapeStyle['fillGradientFillToRect']): string;
/**
 * OOXML gradient tile-flip mode from `a:gradFill/@flip`
 * (`ShapeStyle['fillGradientFlip']`). Controls how the gradient tile is
 * mirrored when tiled:
 *  - `"none"`  -  clamp: gradient stops at 0% and 100%, no repeat.
 *  - `"x"`     -  flip horizontally on each tile.
 *  - `"y"`     -  flip vertically on each tile.
 *  - `"xy"`    -  flip both axes on each tile.
 */
export type GradientTileFlipMode = NonNullable<ShapeStyle['fillGradientFlip']>;
/**
 * Builds a CSS `background-size` + `background-repeat` pair that approximates
 * gradient tiling with flip. Standard CSS does not natively support gradient
 * flipping, so we approximate it by halving the background-size on the flipped
 * axis and repeating; the gradient itself is built with reflected stops (see
 * {@link buildReflectedGradientStops}).
 *
 * @param mode - The OOXML tile-flip mode.
 * @returns CSS properties to apply, or `undefined` if no tiling is needed.
 */
export declare function getGradientTileFlipCss(mode: GradientTileFlipMode | undefined): {
    backgroundSize?: string;
    backgroundRepeat?: string;
} | undefined;
/**
 * Builds the `background-size` / `background-position` / `background-repeat`
 * that confine a gradient to the rectangle described by `a:gradFill/a:tileRect`.
 *
 * `tileRect` LTRB values are 0..1 insets from each edge, so the tile covers
 * `(1 - l - r)` x `(1 - t - b)` of the shape, offset by `l`/`t`. Returns
 * `undefined` when the rect is missing, degenerate, or effectively full-bleed
 * (no meaningful inset), so callers fall through to the plain gradient.
 *
 * Insets may be NEGATIVE, which makes the tile LARGER than the shape: PowerPoint's
 * stock "radial gradient from a corner" preset writes
 * `<a:tileRect l="-100000" t="-100000"/>` so the gradient's focal corner sits a
 * full shape-width outside the box. The percentage-position formula already
 * covers that case (a CSS background position of `100%` pins an oversized
 * image's right/bottom edge to the container's), so the guard tests the
 * MAGNITUDE of `1 - size`: an early `> 0.001` comparison was false for every
 * oversized tile and silently dropped the offset, dragging the focal point back
 * to the shape's own corner and painting a hard blob where PowerPoint renders a
 * soft wash.
 */
export declare function getGradientTileRectCss(tileRect: ShapeStyle['fillGradientTileRect'] | undefined): {
    backgroundSize: string;
    backgroundPosition: string;
    backgroundRepeat: string;
} | undefined;
/**
 * Creates a reflected (mirrored) copy of gradient stops for tile-flip
 * rendering. The original stops run 0->100; the result packs one full
 * forward-backward cycle into 0-100: a forward pass mapped to 0-50 and a
 * mirrored pass mapped to 50-100. Combined with a halved `background-size`
 * (see {@link getGradientTileFlipCss}) this approximates OOXML tile-flip.
 *
 * @param stops - Original sanitized gradient stops (positions 0-100).
 * @returns A new stop array covering 0-100 with forward + mirrored stops.
 */
export declare function buildReflectedGradientStops(stops: SanitizedStop[]): SanitizedStop[];
/**
 * Optional geometry context for {@link buildGradientCss}. Supplying it lets the
 * resolver apply the two OOXML linear-gradient attributes that depend on the
 * owning shape:
 *  - `a:lin/@scaled` (default true): the angle is measured in the shape's unit
 *    square then stretched to the box, so the visual angle depends on the
 *    width/height aspect ratio.
 *  - `a:gradFill/@rotWithShape=false`: the gradient must stay fixed to the page
 *    frame, so it is counter-rotated by the element's own rotation.
 */
export interface GradientRenderContext {
    /** Element rotation in degrees (`PptxElementBase.rotation`). */
    rotation?: number;
    /** Element width in px. */
    width?: number;
    /** Element height in px. */
    height?: number;
    /**
     * The element is a plain rectangle (`prstGeom rect`): a `path="shape"`
     * gradient then follows the box, which is the `path="rect"` field.
     */
    rectangular?: boolean;
    /** The element's preset geometry name, for the `path="shape"` field. */
    shapeType?: string;
    /** The element's preset adjustments. */
    shapeAdjustments?: Record<string, number> | undefined;
    /** The element is a freeform (`a:custGeom`): `path="shape"` paints the circle. */
    freeform?: boolean;
}
/**
 * Converts a structured OOXML gradient on a `ShapeStyle` to a CSS
 * `linear-gradient(...)` / `radial-gradient(...)` string.
 *
 * Falls back to the prebuilt `style.fillGradient` string when no structured
 * stops are present, and returns `undefined` when there is no gradient fill.
 *
 * When `fillGradientFlip` is `x`/`y`/`xy` the linear gradient is built from
 * reflected stops so that, tiled via the matching {@link getGradientTileFlipCss}
 * `background-size`/`background-repeat`, it mirrors per tile the way OOXML
 * tile-flip does. Radial gradients are left unflipped (CSS cannot tile-mirror
 * a radial), matching the React port.
 *
 * @param gradient - The shape style carrying gradient configuration.
 * @param context  - Optional element geometry enabling `@scaled` /
 *                   `@rotWithShape` angle corrections (linear only).
 * @returns A CSS gradient string, or `undefined`.
 */
export declare function buildGradientCss(gradient: ShapeStyle | undefined, context?: GradientRenderContext): string | undefined;
/**
 * Alias of {@link buildGradientCss} preserved for the per-binding gradient
 * modules (React/Angular `color-gradient.ts`) whose public symbol was named
 * `buildCssGradientFromShapeStyle`. Both bindings shim onto this name so their
 * existing consumers and colocated tests keep importing the same symbol.
 *
 * Note: unlike the original per-binding `buildCssGradientFromShapeStyle`, this
 * resolver also applies gradient tile-flip stop reflection for structured
 * linear gradients (see {@link buildGradientCss}); the matching halved/repeating
 * `background-size`/`background-repeat` is applied by {@link getComputedFillStyle}.
 */
export declare const buildCssGradientFromShapeStyle: typeof buildGradientCss;
export { getPatternTile, type PatternTile } from 'ooxml-core/drawingml';
/**
 * Serialises one pattern tile into a standalone inline `<svg>` document, the
 * form a CSS `background-image` data-URI needs. Returns `null` for unknown
 * presets.
 */
export declare function getPatternSvg(preset: string, fg: string, bg: string): string | null;
/** Result of {@link buildPatternFill}. */
export interface PatternFillResult {
    /** CSS `background-image` value (inline SVG data-URI). */
    backgroundImage?: string;
    /** Resolved pattern background colour (hex), used as the CSS `backgroundColor`. */
    backgroundColor?: string;
    /**
     * Optional SVG `<defs>`/filter markup that a renderer can inject into a
     * shared `<svg>` element. Self-contained data-URI patterns do not need
     * this, so it is `undefined` for every current preset; it exists as the
     * extension hook for presets that cannot be expressed as a tiled data-URI.
     */
    svgFilter?: {
        id: string;
        markup: string;
    };
}
/**
 * Converts an OOXML preset pattern fill (`a:pattFill`  -  foreground/background
 * colour plus a preset such as `pct50`, `ltHorz`, `cross`, …) to a CSS
 * background built from an inline SVG data-URI.
 *
 * Mirrors React `buildPatternFillCss`, but accepts a `ShapeStyle` plus the
 * owning element id so future filter-based presets can emit a uniquely-named
 * `svgFilter`. Returns `undefined` when the style is not a pattern fill or the
 * preset is unknown.
 *
 * @param pattern   - The shape style carrying pattern configuration.
 * @param elementId - The owning element id (namespaces any emitted filter id).
 */
export declare function buildPatternFill(pattern: ShapeStyle | undefined, elementId: string): PatternFillResult | undefined;
/**
 * Builds a CSS `background-image` + `background-color` pair for an OOXML pattern
 * fill (`a:pattFill`) directly from a `ShapeStyle`. This is the
 * binding-friendly variant (no `elementId`, no `svgFilter`) that the React and
 * Angular `color-*` modules historically exposed as `buildPatternFillCss`.
 *
 * Returns `undefined` when the style is not a pattern fill or the preset is
 * unknown. Mirrors {@link buildPatternFill} minus the filter-id namespacing.
 *
 * @param style - Resolved shape style.
 */
export declare function buildPatternFillCss(style: ShapeStyle | undefined): {
    backgroundImage: string;
    backgroundColor: string;
} | undefined;
/**
 * All 52 OOXML pattern fill presets.
 * Reference: ECMA-376 §20.1.10.33 (ST_PresetPatternVal).
 */
export declare const OOXML_PATTERN_PRESETS: readonly ['pct5', 'pct10', 'pct20', 'pct25', 'pct30', 'pct40', 'pct50', 'pct60', 'pct70', 'pct75', 'pct80', 'pct90', 'horz', 'vert', 'ltHorz', 'ltVert', 'dkHorz', 'dkVert', 'narHorz', 'narVert', 'wdHorz', 'wdVert', 'dashHorz', 'dashVert', 'cross', 'dnDiag', 'upDiag', 'ltDnDiag', 'ltUpDiag', 'dkDnDiag', 'dkUpDiag', 'wdDnDiag', 'wdUpDiag', 'dashDnDiag', 'dashUpDiag', 'diagCross', 'smCheck', 'lgCheck', 'smGrid', 'lgGrid', 'dotGrid', 'smConfetti', 'lgConfetti', 'horzBrick', 'diagBrick', 'solidDmnd', 'openDmnd', 'dotDmnd', 'plaid', 'sphere', 'weave', 'divot', 'shingle', 'wave', 'trellis', 'zigZag'];
export type OoxmlPatternPreset = (typeof OOXML_PATTERN_PRESETS)[number];
/** Result of {@link getComputedFillStyle}. */
export interface ComputedFillStyle {
    backgroundColor?: string;
    backgroundImage?: string;
    backgroundSize?: string;
    backgroundPosition?: string;
    backgroundRepeat?: string;
    /** Carried through for renderers that need to inject pattern defs. */
    svgFilter?: {
        id: string;
        markup: string;
    };
}
/**
 * Aggregate fill resolver. Resolves the element's fill in the exact order the
 * React `getShapeVisualStyle` uses:
 *
 *   1. image fill  (`fillMode === "image"` + `fillImageUrl`)
 *   2. gradient    (structured `fillGradientStops`, falling back to the
 *                   prebuilt `fillGradient` string)
 *   3. pattern     (`fillMode === "pattern"` + preset)
 *   4. solid       (`fillColor`, unless `fillMode === "none"`)
 *
 * Returns `undefined` when the element carries no shape styling, and an
 * empty-ish object when no fill applies (so callers can spread the result
 * safely).
 *
 * A child of a group whose fill is `a:grpFill` (`fillMode === "group"`)
 * inherits the group's resolved fill: pass the parent group's `ShapeStyle`
 * (`GroupPptxElement.groupFill`) as {@link parentGroupFill} and it is resolved
 * in the child's own box.
 *
 * @param element         - The PPTX element to resolve a fill for.
 * @param parentGroupFill - The enclosing group's fill style, used only when the
 *                          element's own fill is `a:grpFill`.
 */
export declare function getComputedFillStyle(element: PptxElement, parentGroupFill?: ShapeStyle): ComputedFillStyle | undefined;
/**
 * Resolves a concrete {@link ComputedFillStyle} from a {@link ShapeStyle} in the
 * context of `element` (id namespaces pattern filters; geometry drives gradient
 * `@scaled`/`@rotWithShape` corrections). Split out so grpFill children can
 * resolve the parent group's style through the identical pipeline.
 */
export declare function resolveComputedFill(ss: ShapeStyle, element: PptxElement): ComputedFillStyle;
//# sourceMappingURL=fill-style.d.ts.map