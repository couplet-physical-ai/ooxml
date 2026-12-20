/**
 * Pure paint-decision logic for per-sub-path geometry, shared by custom
 * geometry (`a:custGeom`) AND multi-sub-path preset shapes (`a:prstGeom`).
 *
 * Kept free of any view-layer concern (JSX, Vue/Angular templates, DOM) so it
 * is unit-testable in isolation; each binding's SVG emission is a thin ~10-line
 * mapping over its result. Originally lived only in the React package
 * (`viewer/utils/vector-subpath-paint.ts`), which meant Vue and Vanilla (and,
 * for preset shapes, every binding including React) had no way to honour a
 * sub-path's own `@fill`/`@stroke` flags: they flattened every sub-path into
 * one merged path with a single element-level fill, so a stroke-only sub-path
 * inside a filled shape (an open eye/mouth on `smileyFace`) or a shading
 * sub-path (`lighten`/`darken`, the bevel highlight on `actionButton*`) either
 * rendered filled-and-distorted or vanished outright.
 *
 * Both geometry kinds evaluate to the exact same per-sub-path shape -
 * `{ d, fillMode, stroke }` - which is what lets ONE function
 * ({@link buildSubpathPaints}) paint either: `customGeometryPathsToSvgSubpaths`
 * (core) already returns that shape for custom geometry, and preset geometry's
 * `PresetSubpathResult` (`{ d, fill, stroke }`, from core's
 * `evaluatePresetShape`) is a one-line rename away - see
 * `./subpath-fill-overlay`, which resolves *which* elements need this
 * treatment and calls this to build the actual paints.
 */
import type { CustomGeometrySubpathSvg } from 'ooxml-core/pptx';
/**
 * Adjust a fill colour for an OOXML `@fill` mode (`a:path/@fill` on a custom
 * geometry sub-path, or the equivalent flag on a preset sub-path). `norm` /
 * `undefined` return the colour unchanged; `lighten` / `lightenLess` blend
 * towards white and `darken` / `darkenLess` towards black (the `*Less`
 * variants half as strongly). `none` is handled by the caller (no fill
 * emitted) and returns the input here.
 */
export declare function adjustFillForMode(fillHex: string, mode: CustomGeometrySubpathSvg['fillMode']): string;
/** Resolved paint intent for a single geometry sub-path. */
export interface SubpathPaint {
    /** SVG path data for this sub-path. */
    d: string;
    /** Resolved fill paint, or `'none'` when this sub-path opts out of fill. */
    fill: string;
    /** Whether this sub-path draws its stroke (`@stroke` !== 0). */
    stroked: boolean;
}
/**
 * Resolve each sub-path's fill/stroke intent from its `@fill`/`@stroke` flags.
 *
 * A sub-path fills only when the shape has a fill *and* its own mode is not
 * `none`; the fill colour is adjusted per the sub-path's mode. Stroke is drawn
 * unless the sub-path sets `@stroke="0"` (`stroke === false`).
 *
 * Shared between custom geometry and multi-sub-path preset shapes; the caller
 * adapts whichever core evaluator result it has into the common
 * `{ d, fillMode, stroke }` shape first (see `./subpath-fill-overlay`).
 */
export declare function buildSubpathPaints(subpaths: CustomGeometrySubpathSvg[], hasFill: boolean, fillColor: string, fillOpacity: number | undefined): SubpathPaint[];
//# sourceMappingURL=vector-subpath-paint.d.ts.map