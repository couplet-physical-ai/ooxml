/**
 * The CSS a shape's OUTLINE (`a:ln`) is painted with, as one neutral decision.
 *
 * Every binding ended up writing its own two-line version of this
 * (`border: <width> <dash> <colour>`), and each of those copies dropped a
 * different part of `a:ln`:
 *
 *  - `@cmpd` (double / thickThin / thinThick / tri) reached only React and
 *    Angular, because only they passed the compound type to
 *    {@link getCssBorderDashStyle}. Vue, Svelte and Vanilla painted every
 *    compound outline as one solid line.
 *  - `a:miter/@lim` reached only React, which wrote `stroke-miterlimit` on the
 *    shape container. That property is an INHERITED SVG presentation property,
 *    so writing it on the container is what makes both the freeform `<path>` and
 *    the stroke overlay honour it - no per-overlay wiring needed.
 *  - `strokeOpacity` was applied by React and dropped by Svelte.
 *
 * So the outline is resolved here once and each binding only maps the result
 * onto its own style object. One thing deliberately stays OUT: suppressing the
 * border for an element the binding paints as an SVG `<path>` of its own
 * (React's freeform `renderVectorShape`) is a view-layer fact, not a property of
 * the OOXML, so it stays in the binding.
 *
 * @module render/stroke-style
 */
import type { PptxElement, ShapeStyle } from 'ooxml-core/pptx';
import type { CssBorderStyle } from './element-style-transform.js';
/** SVG `stroke-linejoin` values, as `a:ln/a:round|a:bevel|a:miter` map onto them. */
export type SvgStrokeLineJoin = 'miter' | 'round' | 'bevel';
/** SVG `stroke-linecap` values, as `a:ln/@cap` maps onto them. */
export type SvgStrokeLineCap = 'butt' | 'round' | 'square';
/** The resolved CSS outline of a shape. See {@link getComputedStrokeStyle}. */
export interface ComputedStrokeStyle {
    /**
     * `border-width` in px. `0` means "paint no CSS border": either the shape has
     * no painted line at all, or the stroke overlay
     * ({@link suppressesCssBorder}) is painting the outline instead.
     *
     * A compound line keeps the full authored width, which `border-style: double`
     * then divides between its strands and the gap.
     */
    readonly borderWidth: number;
    /**
     * `border-width` as the CSS value to paint: {@link borderWidth} held at one
     * device pixel or more on screen (see `device-pixel-stroke`), `'0px'` when
     * nothing is painted. Bindings write this, not `${borderWidth}px`.
     */
    readonly cssBorderWidth: string;
    /** `border-style`, or `undefined` when nothing is painted. */
    readonly borderStyle: CssBorderStyle | undefined;
    /** `border-color` (already carrying `strokeOpacity`), or `undefined`. */
    readonly borderColor: string | undefined;
    /**
     * The three above as a `border` shorthand (width from {@link cssBorderWidth}),
     * for bindings that write one property. `undefined` when nothing is painted.
     */
    readonly border: string | undefined;
    /** `stroke-linejoin` (inherited into descendant SVG), from `a:ln`'s join. */
    readonly strokeLinejoin: SvgStrokeLineJoin | undefined;
    /** `stroke-linecap` (inherited into descendant SVG), from `a:ln/@cap`. */
    readonly strokeLinecap: SvgStrokeLineCap | undefined;
    /**
     * `stroke-miterlimit` from `a:miter/@lim`, as a plain ratio. Inherited, so
     * writing it on the shape container reaches the freeform path AND the stroke
     * overlay without either of them restating it.
     */
    readonly strokeMiterlimit: number | undefined;
}
/**
 * `a:miter/@lim` as an SVG `stroke-miterlimit`.
 *
 * ECMA-376 types `@lim` as `ST_PositivePercentage`, i.e. 1000ths of a percent
 * (`800000` = 800% = a ratio of 8). SVG's `stroke-miterlimit` is that same ratio
 * and must be >= 1, so the value is clamped rather than emitted invalid. Only
 * meaningful for a mitred join, which is why it is gated on one.
 */
export declare function strokeMiterLimit(style: ShapeStyle | undefined): number | undefined;
/**
 * Resolve the CSS outline of a shape-like element.
 *
 * @param element - The element whose `a:ln` is being painted.
 * @returns A neutral descriptor; `borderWidth === 0` when no CSS border applies.
 */
export declare function getComputedStrokeStyle(element: PptxElement): ComputedStrokeStyle;
//# sourceMappingURL=stroke-style.d.ts.map