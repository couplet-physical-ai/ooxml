/**
 * SVG `<pattern>` paint server for a preset pattern OUTLINE (`a:ln/a:pattFill`).
 *
 * Split out of `svg-gradient-paint.ts` to keep that file (and this one) under
 * this repo's ~300-LOC guideline; both are part of the same "freeform shape
 * needs a real SVG paint server, not a flattened representative colour"
 * effort (see that module's header).
 *
 * @module svg-stroke-pattern-paint
 */
import type { ShapeStyle } from 'ooxml-core/pptx';
/**
 * An SVG `<pattern>` paint server for a preset pattern OUTLINE.
 *
 * The tile is carried as a data-URI `<image>` rather than inline primitives so
 * every binding can render the `<pattern>` from plain attribute bindings, with
 * no raw-markup injection (which Angular's template sanitiser would fight).
 */
export interface SvgPatternDef {
    kind: 'pattern';
    id: string;
    /** Tile size in user-space px; the pattern repeats on this grid. */
    width: number;
    height: number;
    /** `data:image/svg+xml,…` of one rendered tile. */
    href: string;
}
/**
 * Build the SVG paint-server definition for a shape's pattern OUTLINE
 * (`a:ln/a:pattFill`).
 *
 * A CSS `border` cannot be hatched, so a patterned outline was painted with the
 * parser's `strokeColor` - the pattern's foreground - as a flat line: the weave
 * disappeared entirely. Stroking a path with this pattern renders the real tile.
 *
 * Returns `undefined` when the outline is not a pattern or the preset is one we
 * do not draw, so callers keep the solid fallback.
 */
export declare function buildSvgStrokePatternDef(style: ShapeStyle | undefined, elementId: string): SvgPatternDef | undefined;
//# sourceMappingURL=svg-stroke-pattern-paint.d.ts.map