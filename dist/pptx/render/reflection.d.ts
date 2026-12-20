/**
 * `a:reflection` compositing: a real, cross-browser mirrored copy of an
 * element rather than `-webkit-box-reflect`.
 *
 * `-webkit-box-reflect` is Chromium/WebKit only - Firefox does not implement
 * it at all, so every reflected picture/shape in this app rendered nothing
 * whatsoever in Firefox. It also cannot express `@sx`/`@sy` (scale),
 * `@kx`/`@ky` (skew), `@rot` (independent reflection rotation), `@fadeDir`
 * (fade axis), or `@algn` (anchor), so those five attributes were parsed and
 * round-tripped but never rendered even in a browser that DID support the
 * property.
 *
 * This module replaces it with a wrapper style for a mirrored SIBLING node a
 * binding renders just below (or per `@algn`, from) the source element:
 *   - `transform: scale(@sx, @sy)` does BOTH the mirror and the size: OOXML's
 *     `@sy` (ST_Percentage) carries the flip in its SIGN, not as a separate
 *     always-on negation. PowerPoint's own "Reflection, touching" gallery
 *     preset - byte-for-byte what this module's tests and the `audit-text`
 *     COM corpus use - emits `sy="-100000"` (-100%) for an ordinary full
 *     mirror; there is no separate flip flag. Hardcoding an unconditional
 *     `scaleY(-1)` AND then layering `scale(sx, sy)` on top of it (the
 *     pre-fix code) double-applied the flip for every reflection authored
 *     this way: `scaleY(-1) scale(1, -1)` composes to the identity matrix,
 *     so the "reflected" copy rendered as a plain, unmirrored, faded
 *     duplicate - confirmed live in the React demo against `audit-text`
 *     slide 14 ("REFLECTION" rendered twice, both right-side up) before this
 *     fix. `@sy` defaults to `-100000` (not OOXML's own generic
 *     `ST_Percentage` default of `100000`) so a bare `<a:reflection/>` with
 *     no authored scale still mirrors, matching every reflection preset
 *     PowerPoint's gallery actually emits.
 *   - `mask-image`/`-webkit-mask-image` with a `linear-gradient` alpha ramp
 *     reproduces the fade (`@stA`/`@endA`/`@stPos`/`@endPos`/`@blurRad`), at
 *     an angle driven by `@fadeDir` (falling back to the same "fades toward
 *     the far edge" default `-webkit-box-reflect` always used). `mask-image`
 *     is supported unprefixed in Firefox and Chromium alike (Safari still
 *     wants the `-webkit-` form, hence both properties).
 *   - `transform-origin` encodes `@algn`.
 *
 * The wrapper only supplies POSITION/TRANSFORM/MASK; the binding paints the
 * mirrored CONTENT inside it (the resolved fill CSS from
 * `getComputedFillStyle` for a shape, or a cloned `<img>` for a picture) -
 * this module has no opinion on that, so it stays framework- and
 * content-agnostic like every other decision function in this package.
 *
 * `getTextReflectionWrapperStyle` reuses the same computation for a text run's
 * `a:rPr/a:effectLst/a:reflection`: the OOXML element is identical
 * (`CT_ReflectionEffect`), and core's text-run parser
 * (`PptxHandlerRuntimeTextRunEffects.ts`) now extracts the same attribute set
 * onto {@link TextStyle} (`textReflection*`) that the shape parser extracts
 * onto {@link ShapeStyle} - `@dist`/`@stA`/`@endA`/`@blurRad` plus
 * `@sx`/`@sy`/`@kx`/`@ky`/`@rot`/`@fadeDir`/`@algn` - via the same
 * `extractReflectionAttributes` helper, so a text run's reflection composes
 * the identical scale/skew/rotation/fade-direction/anchor transform a
 * shape's does. No fork was needed to reuse {@link getReflectionWrapperStyle}:
 * every `textReflection*` field maps onto the exact same {@link ShapeStyle}
 * field name it already reads.
 *
 * @module render/reflection
 */
import type { ShapeStyle, TextStyle } from 'ooxml-core/pptx';
/**
 * CSS `mask-image`/`-webkit-mask-image` value plus the raw `transform` for a
 * mirrored reflection sibling. Every value is a ready-to-apply CSS string (or
 * `'none'` sentinel avoided - fields are omitted when the browser default
 * already matches), so a binding can spread this directly onto its own style
 * object with no further per-framework logic.
 */
export interface ReflectionWrapperStyle {
    position: 'absolute';
    left: string;
    /** `calc(100% + <dist>px)`: sits `@dist` px below the source element's box. */
    top: string;
    width: string;
    height: string;
    /** `scale(@sx, @sy)` (the sign of `@sy` IS the mirror) composed with `@kx`/`@ky`/`@rot`. */
    transform: string;
    /** Anchor point for the transform above, from `@algn` (default `center top`). */
    transformOrigin: string;
    maskImage: string;
    WebkitMaskImage: string;
    pointerEvents: 'none';
}
/**
 * Compute the reflection wrapper style for a {@link ShapeStyle}, given the
 * element height (needed to convert `@endPos`'s fraction into a px fade
 * length, matching the OOXML semantics).
 *
 * @returns `undefined` when the element has no reflection.
 */
export declare function getReflectionWrapperStyle(style: ShapeStyle | undefined, elementHeight: number): ReflectionWrapperStyle | undefined;
/**
 * {@link getReflectionWrapperStyle} for a text run's `TextStyle`, so a
 * binding's text renderer paints the SAME cross-browser mirrored-sibling
 * wrapper a shape/picture does, rather than a second, `-webkit-box-reflect`
 * based implementation.
 *
 * Maps every `textReflection*` field core's text-run parser extracts onto the
 * identically-named {@link ShapeStyle} fields {@link getReflectionWrapperStyle}
 * already reads, then delegates entirely - no reflection maths is duplicated
 * here. `textReflectionStartOpacity` defaults to `0.5` (matching the CSS this
 * replaces) so a bare `<a:reflection/>` with no attributes still renders,
 * exactly as it did through `-webkit-box-reflect`'s implicit default. A run
 * with no authored scale/skew/rotation/fade-direction/anchor attributes falls
 * through to {@link getReflectionWrapperStyle}'s own defaults (no
 * scale/skew/rotation, fade toward the far edge, top-centre anchor), same as
 * an unadorned `a:reflection` on a shape.
 *
 * @returns `undefined` when the run has no reflection.
 */
export declare function getTextReflectionWrapperStyle(style: TextStyle | undefined, elementHeight: number): ReflectionWrapperStyle | undefined;
//# sourceMappingURL=reflection.d.ts.map