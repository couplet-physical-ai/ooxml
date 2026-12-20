/**
 * The strands of a compound outline (`a:ln/@cmpd`: `dbl`, `thickThin`,
 * `thinThick`, `tri`) carried through a resizing Morph.
 *
 * Measured on PowerPoint 16 (`CreateVideo`, 60 fps, 720p, Morph by object): a
 * 12 pt compound line on a rectangle (and a rounded rectangle) growing from
 * 120 x 80 pt to 480 x 240 pt keeps its band proportions on every frame (a
 * `thickThin` edge reads 10 + 3 px at the start, 15 + 4 across the vertical
 * edges at the widest, 10 + 3 again at the end) while the whole line widens
 * and narrows by the same `W(p) * lerp(w / W0, w / W1, p)` an ordinary line
 * follows. Each strand and the gaps between them scale together, so a strand
 * is its own path traced at its offset in the same path units the plain
 * outline carry uses, and the path's anisotropic scale does the rest.
 *
 * Every strand is its own `<path>` of the outline overlay, so each gets its own
 * baked track (the plan rules address them by position).
 *
 * @module render/morph-shape-carry-strands
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { StrokeClipJoin } from './stroke-clip-outset.js';
/** The offsets of an element's compound strands, when the outline overlay paints them as traced paths. */
export declare function tracedCompoundOffsets(element: PptxElement): number[] | undefined;
/** The compound line of a shape, `undefined` for a single line. */
export declare function compoundLineOf(element: PptxElement): string | undefined;
/**
 * One keyframes body per strand, each stop carrying the strand's path traced
 * along the stop's outline (`userPathAt`, in the path's user units) and the
 * scale that undoes the journey's anisotropy. `undefined` when a strand cannot
 * be traced at some stop or changes its number of points between stops.
 */
export declare function bakeStrandStops(progress: readonly number[], offsets: readonly number[], join: StrokeClipJoin, userPathAt: (p: number) => {
    d: string;
    scale: string;
}): string[] | undefined;
//# sourceMappingURL=morph-shape-carry-strands.d.ts.map