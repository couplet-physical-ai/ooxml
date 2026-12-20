/**
 * Per-sub-path FILL overlay: the shared mechanism behind two structurally
 * identical bugs.
 *
 * Both custom geometry (`a:custGeom`) and preset geometry (`a:prstGeom`) can
 * carry several sub-paths, each with its own `@fill` mode
 * (`norm`/`lighten`/`lightenLess`/`darken`/`darkenLess`/`none`) and `@stroke`
 * flag. Every binding paints a shape as ONE box: a single CSS
 * `background-color` clipped to a single merged `clip-path` built by
 * concatenating every sub-path's `d` together (`getResolvedShapeClipPath`,
 * `buildCustomGeometryClipPath`). That merge is lossy two ways:
 *
 *  - It discards each sub-path's own `@fill`, so a preset's shading/bevel
 *    sub-paths (`lighten`/`darken`, e.g. every `actionButton*`, curved arrows,
 *    `bevel`, `foldedCorner`) paint as flat instead of shaded, and a `fill="none"`
 *    sub-path (`smileyFace`'s eyes/mouth) paints FILLED instead of as an open
 *    stroke - because `clip-path` auto-closes every sub-path.
 *  - It cannot vary the fill AT ALL across sub-paths, so it is architecturally
 *    incapable of the above regardless of which colour is chosen.
 *
 * The fix is the same for both: paint the affected element as layered SVG
 * `<path>`s, each carrying its own resolved fill, instead of one CSS box. This
 * module decides WHICH elements need that (an element needs it only when at
 * least one sub-path's mode is not `norm`/unset, or it opts out of its stroke)
 * and builds the paints via the shared `./vector-subpath-paint`; a binding's
 * `ShapeEffectOverlay` renders the result as an `<svg>` sibling to the shape
 * box (mirroring `buildStrokeOutline`), and `getComputedFillStyle`
 * ({@link suppressesCssFill}) drops the CSS background so the flat colour does
 * not show underneath.
 *
 * A solid (or absent) fill is painted entirely by the overlay. A gradient,
 * pattern or picture fill keeps the single merged clip-path box (a sub-path
 * cannot carry its own paint server) and gets only the shading veils on top
 * (`buildShadingOverlay`).
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { SubpathPaint } from './vector-subpath-paint.js';
/** Everything a binding needs to paint an element's per-sub-path fill overlay. */
export interface SubpathFillOverlay {
    /** One paint per sub-path, in authoring order. */
    readonly paints: readonly SubpathPaint[];
    /** `viewBox` width, in the same coordinate space as every `paints[].d`. */
    readonly viewBoxWidth: number;
    /** `viewBox` height, in the same coordinate space as every `paints[].d`. */
    readonly viewBoxHeight: number;
    /**
     * Set when the overlay paints the fill of a shape that is not clipped (its
     * shadow and glow are a silhouette filter, see `silhouette-effects`), as
     * opposed to the shading sub-paths of a shape that is. A binding that paints
     * the whole fill itself (React's custom geometry and wedge callouts) skips it.
     */
    readonly silhouette?: boolean;
}
/**
 * Whether a binding must drop its CSS `background-color` / `background-image`
 * for this element because {@link buildSubpathFillOverlay} is painting the
 * fill instead. Mirrors `suppressesCssBorder`'s role for the stroke overlay;
 * consumed by shared `getComputedFillStyle`.
 */
export declare function suppressesCssFill(element: PptxElement): boolean;
/**
 * Build the per-sub-path fill overlay for an element, or `undefined` when a
 * single merged fill/clip-path is correct (the ordinary case).
 */
export declare function buildSubpathFillOverlay(element: PptxElement): SubpathFillOverlay | undefined;
//# sourceMappingURL=subpath-fill-overlay.d.ts.map