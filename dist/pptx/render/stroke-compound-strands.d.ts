/**
 * The parallel strands of a compound line (`a:ln/@cmpd`) drawn along the
 * outline itself, not shifted down the page.
 *
 * A compound strand used to be the outline's own path translated by its offset
 * on the y axis (`translate(0, offset)`), which is right only for a horizontal
 * line. Exported from PowerPoint 16 (`Slide.Export`, 1280 x 720), a rectangle
 * with a 12 pt `thickThin` line paints its thick strand outside and the thin
 * one inside on all four sides; the translated copies drew both strands on the
 * top and bottom edges only, shifted, and one smeared band on the sides.
 *
 * Each strand is instead its own path, the outline offset perpendicular to its
 * direction of travel by the strand's offset (negative to the left, as the
 * first strand of a horizontal line drawn left to right lies above it), with
 * the outline's own joins.
 *
 * @module render/stroke-compound-strands
 */
import type { StrokeClipJoin } from './stroke-clip-outset.js';
/**
 * The path of one strand `offset` px off the outline `d`, or `undefined` when
 * the path cannot be traced.
 */
export declare function compoundStrandPath(d: string, offset: number, join: StrokeClipJoin): string | undefined;
/** Strands whose offsets are traced as their own paths along `d` (offset `0` after). */
export declare function traceCompoundStrands<T extends {
    offset: number;
    d?: string;
}>(strands: readonly T[], d: string, join: StrokeClipJoin): T[];
//# sourceMappingURL=stroke-compound-strands.d.ts.map