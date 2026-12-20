/**
 * OOXML gradient fill (`a:gradFill`) → SVG paint server.
 *
 * The CSS resolvers in `fill-style.ts` cover every shape a binding paints as an
 * HTML box (a `background-image` clipped by `clip-path`). Freeform geometry is
 * different: `a:custGeom` shapes are painted as a real SVG `<path>`, and an SVG
 * `fill` attribute cannot take a CSS gradient. Renderers therefore fell back to
 * the parser's *representative* solid colour, so a freeform authored with a
 * left-to-right fade rendered as one flat block and any transparent region of
 * the gradient became opaque (issue #132).
 *
 * This module converts the same structured `ShapeStyle` gradient data into an
 * SVG `<linearGradient>` / `<radialGradient>` descriptor plus the `url(#id)`
 * reference to put in `fill`. It stays framework-agnostic: JSX/template
 * bindings read {@link SvgGradientDef} and emit their own elements, while
 * string-building bindings can use {@link svgGradientMarkup}.
 *
 * Reference: ECMA-376 Part 1, §20.1.8.35 (gradFill) and §20.1.8.49 (path).
 */
import type { ShapeStyle } from 'ooxml-core/pptx';
import type { SvgRectPathGradientDef } from './svg-gradient-rect-path.js';
import type { SvgPatternDef } from './svg-stroke-pattern-paint.js';
export type { SvgPatternDef } from './svg-stroke-pattern-paint.js';
export { buildSvgStrokePatternDef } from './svg-stroke-pattern-paint.js';
/** One `<stop>` of an SVG gradient. */
export interface SvgGradientStopDef {
    /** Stop offset as a fraction of the gradient line (0-1). */
    offset: number;
    /** Stop colour as `#RRGGBB`. */
    color: string;
    /** Stop alpha (0-1). Omitted when the stop is fully opaque. */
    opacity?: number;
}
/** An SVG `<linearGradient>` in `objectBoundingBox` units. */
export interface SvgLinearGradientDef {
    kind: 'linear';
    id: string;
    x1: number;
    y1: number;
    x2: number;
    y2: number;
    stops: SvgGradientStopDef[];
}
/** An SVG `<radialGradient>` in `objectBoundingBox` units. */
export interface SvgRadialGradientDef {
    kind: 'radial';
    id: string;
    cx: number;
    cy: number;
    r: number;
    stops: SvgGradientStopDef[];
}
export type { SvgRectPathGradientDef } from './svg-gradient-rect-path.js';
/** Either flavour of SVG gradient produced by {@link buildSvgGradientDef}. */
export type SvgGradientDef = SvgLinearGradientDef | SvgRadialGradientDef | SvgRectPathGradientDef;
/**
 * Namespace a gradient id to its owning element. SVG ids are document-global,
 * so two shapes with different gradients would otherwise collide on the first
 * one rendered.
 */
export declare function svgGradientId(elementId: string, suffix?: string): string;
/**
 * Build the SVG paint-server definition for a shape's gradient FILL.
 *
 * Returns `undefined` unless the style is a gradient with usable structured
 * stops; callers keep their solid-colour path in that case (a prebuilt
 * `fillGradient` CSS string cannot be expressed as an SVG paint server).
 *
 * `a:gradFill/@flip` and `a:tileRect` are not modelled: SVG `spreadMethod` has
 * no per-tile mirror and freeform gradients in practice author neither.
 *
 * @param style     - The resolved shape style carrying the gradient.
 * @param elementId - The owning element id, used to namespace the gradient id.
 * @param bounds    - The shape's size in px: with it a freeform's circle path is a
 *                    true circle and a `scaled="0"` angle a true angle.
 */
export declare function buildSvgGradientDef(style: ShapeStyle | undefined, elementId: string, bounds?: {
    width: number;
    height: number;
}): SvgGradientDef | undefined;
/**
 * Build the SVG paint-server definition for a shape's gradient OUTLINE
 * (`a:ln/a:gradFill`).
 *
 * A CSS `border` can only take one colour, so a gradient outline was painted
 * with the parser's averaged `strokeColor`: a two-tone outline came out flat and
 * a fade-to-transparent one came out fully opaque. Stroking an SVG path with
 * this paint server renders it properly.
 *
 * The id is namespaced separately from the fill's, so a shape with BOTH a
 * gradient fill and a gradient outline gets two distinct paint servers.
 */
export declare function buildSvgStrokeGradientDef(style: ShapeStyle | undefined, elementId: string): SvgGradientDef | undefined;
/** The `fill`/`stroke` attribute value that references a built definition. */
export declare function svgGradientFillRef(def: SvgGradientDef | SvgPatternDef): string;
/**
 * Serialise a definition to SVG markup, for bindings that build their DOM as a
 * string (the vanilla renderer) rather than through a component tree.
 *
 * Every interpolated field is escaped/coerced here even though upstream
 * builders already sanitize colours and ids: this is the string-concatenation
 * boundary that lands in `innerHTML`, so it stays safe on its own regardless
 * of how a `SvgGradientDef` was constructed.
 */
export declare function svgGradientMarkup(def: SvgGradientDef): string;
//# sourceMappingURL=svg-gradient-paint.d.ts.map