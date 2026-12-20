/**
 * What a line looks like at its ENDS: arrowheads, and how a morph treats a
 * change in them.
 *
 * Measured on PowerPoint 16 (`CreateVideo`, 60 fps, 720p, Morph by object): a
 * connector whose arrowhead changes type or size (triangle to oval, medium to
 * long) keeps its body at full strength and dissolves one head into the other
 * in place (no scaling of the head), and a dashed line turning into another
 * dash pattern blends the two. But a line that GAINS or LOSES something at an
 * end or along its length (an arrowhead at either end appearing or going, a
 * dashed line turning solid or back) is NOT paired: the old line fades out
 * where it stood (body included, gone by about 15-25% of the morph) and the new
 * one fades in from about 50-55%, the unmatched pair's dissolve (compare
 * `morph-geometry-key`), measured over eight such changes in two decks. So the
 * arrowheads and the dash are part of the pair's appearance, like its fill.
 *
 * @module render/morph-line-ends
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** The normalised arrowheads of a connector style: no head is `''`, a default size is `med`. */
export declare function morphArrowSignature(style: object | undefined): string;
/**
 * Whether two connectors differ in having a dash or an arrowhead at an end,
 * which PowerPoint does not pair on identity alone (a `!!` name still does).
 */
export declare function morphLineEndsBreakPair(from: PptxElement, to: PptxElement): boolean;
//# sourceMappingURL=morph-line-ends.d.ts.map